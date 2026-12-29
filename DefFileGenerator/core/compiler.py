"""Unified DefinitionCompiler, Quality Scorecard, and dual CSV/INI orchestration."""

from __future__ import annotations

import csv
import io
import math
import tempfile
from collections import Counter
from collections.abc import Callable, Iterable, Mapping
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendContext,
    BackendRegistry,
    BackendResult,
)
from DefFileGenerator.core.ir import (
    IRModel,
    ir_from_csv_text,
    ir_to_webdyn_rows,
)
from DefFileGenerator.core.models import (
    UNREPRESENTABLE_CLASSIC_SWAPS,
    GeneratorConfig,
    ValidationReport,
    peek_generator,
)
from DefFileGenerator.core.protocol_intel import (
    VALID_ADDRESS_CONVENTIONS,
    VALID_BYTE_ORDERS,
    VALID_DEDUPLICATE_POLICIES,
    canonicalize_unit,
)
from DefFileGenerator.core.sanitization import parse_numeric
from DefFileGenerator.io_utils import (
    paths_refer_to_same_file,
    staged_bytes_output,
    staged_text_output,
    version_ledger_path,
)


@dataclass
class CompileOptions:
    """Configuration options for unified DefinitionCompiler runs."""

    manufacturer: str = "Manufacturer"
    model: str = "Model"
    protocol: str = "Modbus"
    category: str = "Inverter"
    forced_write: str = ""
    address_offset: int = 0
    address_convention: str = "none"
    byte_order: str | None = None
    sort_registers: bool = False
    deduplicate_policy: str = "warn"
    canonicalize_units: bool = True
    extract_units_from_name: bool = True
    canonical_tags: bool = True
    auto_tag: bool = True
    strict_validation: bool = True
    encoding: str = "utf-8"
    sheet_name: str | None = None
    pages: int | list[int | str] | str | None = None
    enable_ocr: bool = False
    mapping: dict[str, str] | None = None
    emit_classic_ini: bool = False
    ini_split_64bit: bool = True
    ini_optimize: bool = True
    ini_max_gap: int = 4
    ini_max_read_regs: int = 64
    verify_loopback: bool = False
    export_targets: tuple[str, ...] | list[str] = ()
    sunspec_base_address: int | None = None
    include_pdf: bool = False
    unit_id: int = 1
    host: str = "192.168.1.100"
    port: int = 502

    def __post_init__(self) -> None:
        if self.address_convention not in VALID_ADDRESS_CONVENTIONS:
            raise ValueError(f"Unknown address convention: {self.address_convention!r}")
        if self.byte_order is not None:
            norm = self.byte_order.strip().upper()
            if norm:
                if norm not in VALID_BYTE_ORDERS:
                    raise ValueError(f"Unknown byte order: {self.byte_order!r}")
                self.byte_order = norm
            else:
                self.byte_order = None
        if self.deduplicate_policy not in VALID_DEDUPLICATE_POLICIES:
            raise ValueError(f"Unknown deduplicate policy: {self.deduplicate_policy!r}")
        if not (0 <= self.ini_max_gap <= 32):
            raise ValueError(f"ini_max_gap must be in 0..32, got {self.ini_max_gap}")
        if not (1 <= self.ini_max_read_regs <= 125):
            raise ValueError(f"ini_max_read_regs must be in 1..125, got {self.ini_max_read_regs}")
        if self.export_targets:
            registry = BackendRegistry.default()
            self.export_targets = tuple(registry.resolve_name(t) for t in self.export_targets)


@dataclass
class QualityScorecard:
    """Deterministic 0-100 quality assessment of a compiled definition."""

    score: int
    grade: str
    dimensions: dict[str, int]
    metrics: dict[str, Any]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def compute_quality_scorecard(
    csv_text: str,
    validation: ValidationReport,
    *,
    ini_stats: dict[str, Any] | None = None,
    loopback: dict[str, Any] | None = None,
) -> QualityScorecard:
    """Compute a 5-dimension quality score (0-100) and letter grade for a definition CSV."""
    from DefFileGenerator.semantics.tags import is_canonical_sunpm_tag

    error_count = sum(1 for iss in validation.issues if iss.severity == "ERROR")
    overlap_count = sum(1 for iss in validation.issues if iss.code == "ADDRESS_OVERLAP")

    syntax_pts = 40 if (validation.is_valid and error_count == 0) else max(0, 40 - 10 * error_count)
    overlap_pts = max(0, 15 - 5 * overlap_count)

    rows = [
        r
        for r in csv.reader(io.StringIO(csv_text.lstrip("\ufeff"), newline=""), delimiter=";")
        if r and any(r)
    ]
    data_rows = rows[1:] if len(rows) > 1 else []
    total = len(data_rows)
    if total == 0:
        return QualityScorecard(
            score=0,
            grade="F",
            dimensions={
                "syntax_and_pillars": 0,
                "overlap_hygiene": 0,
                "semantic_tags": 0,
                "units_and_scaling": 0,
                "verification_and_packing": 0,
            },
            metrics={
                "register_count": 0,
                "error_count": error_count,
                "overlap_count": overlap_count,
                "tag_coverage_pct": 0.0,
                "canonical_tag_pct": 0.0,
                "ini_packing_efficiency_pct": (
                    ini_stats.get("packing_efficiency_pct") if ini_stats else None
                ),
                "loopback_passed": loopback.get("passed") if loopback else None,
            },
        )

    tagged = 0
    canonical_tagged = 0
    valid_scaling = 0
    with_unit = 0
    canonical_units_count = 0

    for row in data_rows:
        if len(row) < 11:
            continue
        tag = row[6].strip()
        if tag:
            tagged += 1
            if is_canonical_sunpm_tag(tag):
                canonical_tagged += 1

        coef_a = parse_numeric(row[7], default=math.nan)
        coef_b = parse_numeric(row[8], default=math.nan)
        if math.isfinite(coef_a) and coef_a != 0 and math.isfinite(coef_b):
            valid_scaling += 1

        unit = row[9].strip()
        if unit:
            with_unit += 1
            if canonicalize_unit(unit) == unit:
                canonical_units_count += 1

    tag_cov = (tagged / total) if total else 0.0
    canon_tag_ratio = (canonical_tagged / total) if total else 0.0
    semantic_pts = round(10.0 * tag_cov + 10.0 * canon_tag_ratio)

    scaling_ratio = (valid_scaling / total) if total else 0.0
    unit_pts = 5 if with_unit == 0 else round(5.0 * (canonical_units_count / with_unit))
    units_scaling_pts = round(10.0 * scaling_ratio) + unit_pts

    if loopback is None:
        loop_pts = 3
    else:
        loop_pts = (
            5 if (loopback.get("passed") and loopback.get("csv_signals_verified", 0) > 0) else 0
        )

    if ini_stats is None:
        pack_pts = 3
    else:
        eff = float(ini_stats.get("packing_efficiency_pct", 0.0))
        pack_pts = min(5, round(eff / 20.0)) if eff > 0.0 else 0
    verif_pts = loop_pts + pack_pts

    total_score = max(
        0, min(100, syntax_pts + overlap_pts + semantic_pts + units_scaling_pts + verif_pts)
    )
    if total_score >= 95:
        grade = "A+"
    elif total_score >= 88:
        grade = "A"
    elif total_score >= 75:
        grade = "B"
    elif total_score >= 60:
        grade = "C"
    elif total_score >= 40:
        grade = "D"
    else:
        grade = "F"

    return QualityScorecard(
        score=total_score,
        grade=grade,
        dimensions={
            "syntax_and_pillars": syntax_pts,
            "overlap_hygiene": overlap_pts,
            "semantic_tags": semantic_pts,
            "units_and_scaling": units_scaling_pts,
            "verification_and_packing": verif_pts,
        },
        metrics={
            "register_count": total,
            "error_count": error_count,
            "overlap_count": overlap_count,
            "tag_coverage_pct": round(100.0 * tag_cov, 1),
            "canonical_tag_pct": round(100.0 * canon_tag_ratio, 1),
            "ini_packing_efficiency_pct": (
                ini_stats.get("packing_efficiency_pct") if ini_stats else None
            ),
            "loopback_passed": loopback.get("passed") if loopback else None,
        },
    )


@dataclass
class CompileResult:
    """Complete result returned by DefinitionCompiler."""

    success: bool
    is_valid: bool
    register_count: int
    csv_content: str
    output_csv: Path | None
    validation: ValidationReport
    scorecard: QualityScorecard
    diagnostics: list[dict[str, Any]] = field(default_factory=list)
    ini_content: str | None = None
    output_ini: Path | None = None
    ini_stats: dict[str, Any] | None = None
    ini_skipped: list[str] = field(default_factory=list)
    loopback: dict[str, Any] | None = None
    ir_model: IRModel | None = None
    exported_targets: dict[str, BackendResult] = field(default_factory=dict)

    def to_summary_dict(self) -> dict[str, Any]:
        return {
            "success": self.success,
            "is_valid": self.is_valid,
            "register_count": self.register_count,
            "output_csv": str(self.output_csv) if self.output_csv else None,
            "output_ini": str(self.output_ini) if self.output_ini else None,
            "scorecard": self.scorecard.to_dict(),
            "ini_stats": self.ini_stats,
            "ini_skipped_count": len(self.ini_skipped),
            "loopback": self.loopback,
            "diagnostics_count": len(self.diagnostics),
            "ir_schema_version": self.ir_model.ir_schema_version if self.ir_model else None,
            "exported_targets": sorted(self.exported_targets.keys()),
        }


class DefinitionCompiler:
    """Unified compiler orchestrating IR v3, tagging, INI packing, scoring, loopback, and backends."""

    def compile_to_ir(
        self,
        rows: Iterable[dict[str, Any]],
        options: CompileOptions,
    ) -> IRModel:
        """Compile raw/normalized register rows into a validated Canonical Modbus IR v3 model."""
        compiled = self.compile_rows(rows, options)
        if compiled.ir_model is None:
            raise RuntimeError("Compiler did not produce an IRModel")
        return compiled.ir_model

    def compile_file_to_ir(
        self,
        input_path: str | Path,
        options: CompileOptions,
    ) -> IRModel:
        """Extract registers from *input_path* and compile into a Canonical Modbus IR v3 model."""
        compiled = self.compile_file(input_path, options)
        if compiled.ir_model is None:
            raise RuntimeError("Compiler did not produce an IRModel")
        return compiled.ir_model

    def compile_ir(
        self,
        ir_model: IRModel,
        options: CompileOptions | None = None,
        *,
        output_csv: str | Path | None = None,
        output_ini: str | Path | None = None,
        export_dir: str | Path | None = None,
    ) -> CompileResult:
        """Compile a pre-built IRModel through validation, scoring, loopback, and backend lowering."""
        opts = options or CompileOptions(
            manufacturer=ir_model.manufacturer,
            model=ir_model.model,
            protocol=ir_model.protocol,
            category=ir_model.category,
            forced_write=ir_model.forced_write,
            auto_tag=False,
            sunspec_base_address=ir_model.sunspec_base_address,
        )
        rows = ir_to_webdyn_rows(ir_model)
        result = self.compile_rows(
            rows,
            opts,
            output_csv=output_csv,
            output_ini=output_ini,
            export_dir=export_dir,
            _preset_ir=ir_model,
        )
        return result

    def compile_rows(
        self,
        rows: Iterable[dict[str, Any]],
        options: CompileOptions,
        *,
        output_csv: str | Path | None = None,
        output_ini: str | Path | None = None,
        export_dir: str | Path | None = None,
        overwrite: bool = True,
        _protected_paths: Iterable[str | Path] = (),
        _preset_ir: IRModel | None = None,
        _run_generator_fn: Callable[..., Any] | None = None,
    ) -> CompileResult:
        """Compile normalized or raw register dictionaries into validated CSV (and optional INI / backends)."""
        from DefFileGenerator.def_gen import Generator, run_generator
        from DefFileGenerator.virtual_lab.modbus_sim import verify_definition_loopback
        from DefFileGenerator.webdynsun_ini import (
            _TYPE64,
            convert_sunpm_csv_to_webdynsun_ini,
        )

        diagnostics: list[dict[str, Any]] = []
        target_csv = Path(output_csv) if output_csv is not None else None
        target_ini = Path(output_ini) if output_ini is not None else None
        target_export_dir = Path(export_dir) if export_dir is not None else None
        protected_list = [Path(p) for p in _protected_paths if p is not None]
        for dest in (target_csv, target_ini):
            if dest is None:
                continue
            for prot in protected_list:
                if paths_refer_to_same_file(str(dest), str(prot)):
                    raise ValueError(f"Output path {dest} must differ from source document.")
            if not overwrite and dest.exists():
                raise FileExistsError(
                    f"Output file '{dest}' already exists. Use --force to overwrite."
                )
        captured_rows: list[dict[str, Any]] = []
        explicit_input_indices: set[int] = set()

        def _capture_rows(src_rows: Iterable[dict[str, Any]]) -> Iterable[dict[str, Any]]:
            for idx, item in enumerate(src_rows):
                row_copy = dict(item)
                captured_rows.append(row_copy)
                has_explicit_tag = any(
                    k is not None and str(k).lower().strip() == "tag" and str(v or "").strip() != ""
                    for k, v in row_copy.items()
                )
                if has_explicit_tag:
                    explicit_input_indices.add(idx)
                yield item

        with tempfile.TemporaryDirectory(prefix="dfg_compile_") as tmp_dir:
            stage_dir = Path(tmp_dir)
            stage_csv = stage_dir / "compiled.csv"
            stage_ini = stage_dir / "compiled.ini"

            cfg = GeneratorConfig(
                output=str(stage_csv),
                manufacturer=options.manufacturer,
                model=options.model,
                protocol=options.protocol,
                category=options.category,
                forced_write=options.forced_write,
                address_offset=options.address_offset,
                strict_validation=options.strict_validation,
                encoding="utf-8",
                diagnostics=diagnostics,
                address_convention=options.address_convention,
                byte_order=options.byte_order,
                sort_registers=options.sort_registers,
                deduplicate_policy=options.deduplicate_policy,
                canonicalize_units=options.canonicalize_units,
                extract_units_from_name=options.extract_units_from_name,
            )

            ok = (_run_generator_fn or run_generator)(cfg, input_data=_capture_rows(rows))
            if not ok or not stage_csv.is_file():
                overlap_msg = next(
                    (
                        d["message"]
                        for d in reversed(diagnostics)
                        if d.get("code") == "ADDRESS_OVERLAP"
                    ),
                    None,
                )
                if options.deduplicate_policy == "strict" and overlap_msg:
                    raise ValueError(f"Duplicate or overlapping register rejected: {overlap_msg}")
                raise ValueError("Core generator failed to produce a valid definition CSV.")

            if options.auto_tag:
                from DefFileGenerator.knowledge_miner import enrich_definition_file

                explicit_row_counts: Counter[tuple[str, str, str, str]] = Counter()
                has_normalized_diags = False
                for diag in diagnostics:
                    if diag.get("code") != "NORMALIZED":
                        continue
                    has_normalized_diags = True
                    out_row = diag.get("output")
                    line_no = diag.get("line")
                    if (
                        isinstance(out_row, Mapping)
                        and isinstance(line_no, int)
                        and (line_no - 2) in explicit_input_indices
                    ):
                        explicit_row_counts[
                            (
                                str(out_row.get("Info1", "")).strip(),
                                str(out_row.get("Info2", "")).strip(),
                                str(out_row.get("Name", "")).strip(),
                                str(out_row.get("Tag", "")).strip(),
                            )
                        ] += 1

                fallback_slugs: dict[int, str] = {}
                stage_rows = list(
                    csv.reader(
                        io.StringIO(stage_csv.read_bytes().decode("utf-8"), newline=""),
                        delimiter=";",
                    )
                )
                cleared_any = False
                for r_idx in range(1, len(stage_rows)):
                    row_cells = stage_rows[r_idx]
                    if len(row_cells) < 7:
                        continue
                    cur_tag = row_cells[6].strip()
                    if has_normalized_diags:
                        row_key = (
                            row_cells[1].strip(),
                            row_cells[2].strip(),
                            row_cells[5].strip(),
                            cur_tag,
                        )
                        if explicit_row_counts[row_key] > 0:
                            explicit_row_counts[row_key] -= 1
                            is_explicit = True
                        else:
                            is_explicit = False
                    else:
                        is_explicit = (r_idx - 1) in explicit_input_indices
                    if cur_tag and not is_explicit:
                        fallback_slugs[r_idx] = cur_tag
                        row_cells[6] = ""
                        cleared_any = True
                if cleared_any:
                    with open(stage_csv, "w", encoding="utf-8", newline="") as stage_fp:
                        csv.writer(stage_fp, delimiter=";", lineterminator="\r\n").writerows(
                            stage_rows
                        )

                enrich_definition_file(
                    str(stage_csv), str(stage_csv), equipment_type=options.category
                )

                if fallback_slugs:
                    enriched_rows = list(
                        csv.reader(
                            io.StringIO(stage_csv.read_bytes().decode("utf-8"), newline=""),
                            delimiter=";",
                        )
                    )
                    used_tags = {
                        r[6].strip() for r in enriched_rows[1:] if len(r) > 6 and r[6].strip()
                    }
                    restored_any = False
                    for r_idx, slug in fallback_slugs.items():
                        if r_idx < len(enriched_rows) and len(enriched_rows[r_idx]) > 6:
                            if not enriched_rows[r_idx][6].strip() and slug not in used_tags:
                                enriched_rows[r_idx][6] = slug
                                used_tags.add(slug)
                                restored_any = True
                    if restored_any:
                        with open(stage_csv, "w", encoding="utf-8", newline="") as stage_fp:
                            csv.writer(stage_fp, delimiter=";", lineterminator="\r\n").writerows(
                                enriched_rows
                            )

            report = Generator().validate_csv_detailed(
                str(stage_csv), strict=options.strict_validation
            )
            csv_content = stage_csv.read_bytes().decode("utf-8")
            try:
                csv_content.encode(options.encoding)
            except (LookupError, UnicodeEncodeError) as exc:
                raise ValueError(
                    f"Compiled CSV contains characters incompatible with encoding "
                    f"{options.encoding!r}: {exc}"
                ) from exc

            ini_content: str | None = None
            ini_stats: dict[str, Any] | None = None
            ini_skipped: list[str] = []
            if options.emit_classic_ini or target_ini is not None:
                parsed_csv = list(csv.reader(io.StringIO(csv_content, newline=""), delimiter=";"))
                if any(
                    len(r) > 3 and r[3].strip().upper() in UNREPRESENTABLE_CLASSIC_SWAPS
                    for r in parsed_csv[1:]
                ):
                    raise ValueError(
                        "Classic INI cannot represent non-native 16/32-bit byte swaps without data corruption"
                    )
                ini_stats = {}
                try:
                    _, ini_skipped = convert_sunpm_csv_to_webdynsun_ini(
                        stage_csv,
                        stage_ini,
                        split_64bit=options.ini_split_64bit,
                        optimize=options.ini_optimize,
                        max_gap=options.ini_max_gap,
                        max_read_regs=options.ini_max_read_regs,
                        stats=ini_stats,
                    )
                except ValueError as exc:
                    if not options.ini_split_64bit:
                        raise
                    if any(
                        len(r) > 3 and _TYPE64.fullmatch(r[3].strip().upper())
                        for r in parsed_csv[1:]
                    ):
                        diagnostics.append(
                            {
                                "line": 0,
                                "severity": "WARNING",
                                "code": "INI_SPLIT64_DROPPED_64BIT",
                                "field": "ini",
                                "message": (
                                    "Classic INI fell back to split_64bit=False; 64-bit registers "
                                    f"were omitted: {exc}"
                                ),
                            }
                        )
                    diagnostics.append(
                        {
                            "line": 0,
                            "code": "INI_FALLBACK_NO_SPLIT64",
                            "field": "ini",
                            "message": str(exc),
                        }
                    )
                    ini_stats = {}
                    _, ini_skipped = convert_sunpm_csv_to_webdynsun_ini(
                        stage_csv,
                        stage_ini,
                        split_64bit=False,
                        optimize=options.ini_optimize,
                        max_gap=options.ini_max_gap,
                        max_read_regs=options.ini_max_read_regs,
                        stats=ini_stats,
                    )
                ini_content = stage_ini.read_bytes().decode("utf-8")

            loopback: dict[str, Any] | None = None
            if options.verify_loopback:
                loopback = verify_definition_loopback(
                    stage_csv, stage_ini if stage_ini.is_file() else None
                )

            scorecard = compute_quality_scorecard(
                csv_content, report, ini_stats=ini_stats, loopback=loopback
            )

            if _preset_ir is not None:
                ir_model = _preset_ir.model_copy(update={"quality_scorecard": scorecard.to_dict()})
            else:

                def _pick_src(src_map: Mapping[str, Any], *keys: str) -> str:
                    lower_map = {
                        str(k).lower().strip(): v for k, v in src_map.items() if k is not None
                    }
                    for k in keys:
                        val = lower_map.get(k.lower())
                        if val is not None and str(val).strip() != "":
                            return str(val).strip()
                    return ""

                aligned_sources: list[dict[str, Any]] = []
                for diag in diagnostics:
                    if diag.get("code") != "NORMALIZED":
                        continue
                    out_row = diag.get("output")
                    line_no = diag.get("line")
                    if not isinstance(out_row, Mapping) or not isinstance(line_no, int):
                        continue
                    src_idx = line_no - 2
                    if 0 <= src_idx < len(captured_rows):
                        orig = dict(captured_rows[src_idx])
                        orig.setdefault(
                            "raw_address", _pick_src(orig, "Info2", "Address", "address")
                        )
                        orig.setdefault("raw_type", _pick_src(orig, "Info3", "Type", "type"))
                        orig.setdefault(
                            "raw_fc",
                            _pick_src(
                                orig,
                                "Info1",
                                "RegisterType",
                                "registertype",
                                "Function",
                                "FunctionCode",
                                "FC",
                            ),
                        )
                        orig.setdefault(
                            "raw_scaling",
                            _pick_src(orig, "ScaleFactor", "scalefactor")
                            or _pick_src(orig, "CoefA", "Factor", "factor"),
                        )
                        orig.setdefault("raw_unit", _pick_src(orig, "Unit", "unit"))
                        orig.setdefault(
                            "raw_access",
                            _pick_src(orig, "ReadWrite", "Access", "access", "Action", "action"),
                        )
                        orig["_compiled_fc"] = str(out_row.get("Info1", "")).strip()
                        orig["_compiled_addr"] = str(out_row.get("Info2", "")).strip()
                        orig["_compiled_name"] = str(out_row.get("Name", "")).strip()
                        aligned_sources.append(orig)

                ir_model = ir_from_csv_text(
                    csv_content,
                    source_rows=aligned_sources if aligned_sources else captured_rows,
                    scorecard=scorecard.to_dict(),
                    address_convention="none",
                    address_convention_provenance=options.address_convention,  # type: ignore[arg-type]
                    sunspec_base_address=options.sunspec_base_address,
                )

            exported_targets: dict[str, BackendResult] = {}
            if options.export_targets:
                registry = BackendRegistry.default()
                ctx = BackendContext(
                    csv_content=csv_content,
                    ini_content=ini_content,
                    ini_stats=ini_stats,
                    scorecard=scorecard,
                    ini_optimize=options.ini_optimize,
                    ini_max_gap=options.ini_max_gap,
                    ini_max_read_regs=options.ini_max_read_regs,
                    ini_split_64bit=options.ini_split_64bit,
                    unit_id=options.unit_id,
                    host=options.host,
                    port=options.port,
                    include_pdf=options.include_pdf,
                    filename_stem=target_csv.stem if target_csv else None,
                )
                exported_targets = registry.export_many(
                    ir_model, options.export_targets, context=ctx
                )

            targets_ok = all(res.success for res in exported_targets.values())
            overall_success = bool(
                report.is_valid
                and targets_ok
                and (loopback is None or loopback.get("passed", False))
            )
            if overall_success:
                from DefFileGenerator.versioning import sync_versioning_for_output

                export_writes: list[tuple[Path, str | bytes, str]] = []
                if target_export_dir is not None and exported_targets:
                    for b_res in exported_targets.values():
                        for art in b_res.artifacts:
                            safe_name = Path(art.filename).name
                            if not safe_name:
                                continue
                            dest_path = target_export_dir / safe_name
                            if target_csv is not None and paths_refer_to_same_file(
                                str(dest_path), str(target_csv)
                            ):
                                continue
                            if target_ini is not None and paths_refer_to_same_file(
                                str(dest_path), str(target_ini)
                            ):
                                continue
                            for prot in protected_list:
                                if paths_refer_to_same_file(str(dest_path), str(prot)):
                                    raise ValueError(
                                        f"Output path {dest_path} must differ from source document."
                                    )
                            if not overwrite and dest_path.exists():
                                raise FileExistsError(
                                    f"Output file '{dest_path}' already exists. Use --force to overwrite."
                                )
                            export_writes.append((dest_path, art.content, art.encoding))

                if target_csv is not None:
                    target_csv.parent.mkdir(parents=True, exist_ok=True)
                    with staged_text_output(str(target_csv), encoding=options.encoding) as fp:
                        fp.write(csv_content)
                    sync_versioning_for_output(target_csv)
                if target_ini is not None and ini_content is not None:
                    target_ini.parent.mkdir(parents=True, exist_ok=True)
                    with staged_text_output(str(target_ini), encoding="utf-8") as fp:
                        fp.write(ini_content)
                    sync_versioning_for_output(target_ini)
                if target_export_dir is not None and export_writes:
                    target_export_dir.mkdir(parents=True, exist_ok=True)
                    for dest_path, content, art_encoding in export_writes:
                        if isinstance(content, bytes):
                            with staged_bytes_output(str(dest_path)) as bfp:
                                bfp.write(content)
                        else:
                            with staged_text_output(str(dest_path), encoding=art_encoding) as tfp:
                                tfp.write(content)

        return CompileResult(
            success=overall_success,
            is_valid=report.is_valid,
            register_count=report.register_count,
            csv_content=csv_content,
            output_csv=target_csv,
            validation=report,
            scorecard=scorecard,
            diagnostics=diagnostics,
            ini_content=ini_content,
            output_ini=target_ini,
            ini_stats=ini_stats,
            ini_skipped=ini_skipped,
            loopback=loopback,
            ir_model=ir_model,
            exported_targets=exported_targets,
        )

    def compile_file(
        self,
        input_path: str | Path,
        options: CompileOptions,
        *,
        output_csv: str | Path | None = None,
        output_ini: str | Path | None = None,
        export_dir: str | Path | None = None,
        overwrite: bool = True,
        _protected_paths: Iterable[str | Path] = (),
        _run_generator_fn: Callable[..., Any] | None = None,
    ) -> CompileResult:
        """Extract registers from a source document and compile via compile_rows."""
        from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS, Extractor

        src = Path(input_path)
        if not src.is_file():
            raise FileNotFoundError(f"Source file not found: {src}")
        for dest in (output_csv, output_ini):
            if dest is None:
                continue
            if paths_refer_to_same_file(str(src), str(dest)):
                raise ValueError(f"Output path {dest} must differ from source document.")
            ledger = version_ledger_path(dest)
            if ledger is not None and paths_refer_to_same_file(str(src), str(ledger)):
                raise ValueError("Version ledger path must differ from source document.")
        if (
            output_csv is not None
            and output_ini is not None
            and paths_refer_to_same_file(str(output_csv), str(output_ini))
        ):
            raise ValueError("Output CSV and INI paths must differ.")

        ext = src.suffix.lower()
        if ext not in SUPPORTED_EXTRACT_EXTENSIONS:
            supported = ", ".join(sorted(SUPPORTED_EXTRACT_EXTENSIONS))
            raise ValueError(
                f"Unsupported input extension: {ext}. Supported extensions: {supported}"
            )

        extractor = Extractor(options.mapping)
        raw_tables = extractor.extract_file(
            src,
            sheet_name=options.sheet_name,
            pages=options.pages,
            enable_ocr=options.enable_ocr,
        )

        has_data, peeked_tables = peek_generator(raw_tables)
        if not has_data:
            raise ValueError(f"No register tables extracted from {src}")

        mapped = extractor.map_and_clean(
            peeked_tables,
            address_offset=0,
            canonical_tags=options.canonical_tags,
        )
        has_rows, peeked_rows = peek_generator(mapped)
        if not has_rows:
            raise ValueError(f"No valid registers mapped from {src}")

        return self.compile_rows(
            peeked_rows,
            options,
            output_csv=output_csv,
            output_ini=output_ini,
            export_dir=export_dir,
            overwrite=overwrite,
            _protected_paths=(src, *_protected_paths),
            _run_generator_fn=_run_generator_fn,
        )
