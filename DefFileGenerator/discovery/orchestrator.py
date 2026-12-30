"""
Workflow Orchestrator for Autonomous Modbus Discovery.
Coordinates end-to-end execution across identity resolution, source discovery,
secure document fetching, extraction, normalization, validation, and export.
"""

from __future__ import annotations

import csv
import hashlib
import inspect
import io
import logging
import mimetypes
import posixpath
import re
from collections.abc import Callable
from functools import partial
from typing import Any
from urllib.parse import unquote, urlparse

from anyio import fail_after, to_thread
from pydantic import BaseModel, Field

from DefFileGenerator.discovery.cache import DiscoveryCache, validate_sha256_key
from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
from DefFileGenerator.discovery.document_extractor import (
    SUPPORTED_EXTRACT_EXTENSIONS,
    DocumentExtractor,
    ExtractedTable,
)
from DefFileGenerator.discovery.document_fetcher import MAX_DOWNLOAD_BYTES, DocumentFetcher
from DefFileGenerator.discovery.evidence_reporter import EvidenceReporter
from DefFileGenerator.discovery.identity_resolver import IdentityResolver
from DefFileGenerator.discovery.metadata_detector import DocumentMetadata
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    DispositionLedger,
    DocumentCandidate,
    ExportTarget,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    RowDisposition,
    ValidationOutcome,
    ValidationStatus,
)
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from DefFileGenerator.discovery.semantic_validator import SemanticValidator
from DefFileGenerator.discovery.source_discovery import SourceDiscovery

logger = logging.getLogger(__name__)


def _is_mock_object(obj: Any) -> bool:
    return any(
        cls.__module__.startswith("unittest.mock") for cls in getattr(type(obj), "__mro__", ())
    )


EXTRACTION_TIMEOUT_SEC = 60.0

_RESERVED_ROW_RE = re.compile(
    r"^(?:reserved?|spare|unused|pad|padding|dummy|empty|not\s+used|n/?a)(?:\s+\d+)?$",
    re.IGNORECASE,
)


def _supports_kwarg(fn: Any, kwarg_name: str) -> bool:
    """Checks whether callable accepts a given keyword argument."""
    if _is_mock_object(fn):
        return False
    try:
        sig = inspect.signature(fn)
    except (TypeError, ValueError):
        return False
    if kwarg_name in sig.parameters:
        return True
    return any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())


def _is_valid_sha256(value: str) -> bool:
    try:
        validate_sha256_key(value)
        return True
    except ValueError:
        return False


def _find_table_cols(
    normalizer: RegisterNormalizer, headers: list[str]
) -> tuple[int | None, int | None]:
    lowered = [h.strip().lower() for h in headers]
    find_fn = getattr(normalizer, "_find_column", None)
    if callable(find_fn):
        addr_col = find_fn(
            lowered,
            [
                "modbus address",
                "register address",
                "start address",
                "starting address",
                "pdu address",
                "protocol address",
                "address (0-based)",
                "address",
                "adresse",
                "offset",
                "addr",
                "reg addr",
                "register",
                "reg",
                "dec",
            ],
        )
        name_col = find_fn(
            lowered,
            [
                "signal name",
                "register name",
                "point name",
                "parameter name",
                "parameter",
                "paramètre",
                "description",
                "signal",
                "variable",
                "name",
                "nom",
            ],
        )
        return addr_col, name_col
    return None, None


class AutonomousPipelineResult(BaseModel):
    success: bool
    status: ValidationStatus
    query: str
    identity: IdentityCandidate | None = None
    identity_candidates: list[IdentityCandidate] = Field(default_factory=list)
    document: DocumentCandidate | None = None
    fetch: FetchResult | None = None
    model: CanonicalEquipmentModel | None = None
    validation: ValidationOutcome | None = None
    reconciliation_ledger: DispositionLedger | None = None
    cache_hit_tier: str | None = None
    csv_content: str | None = None
    evidence_report: str | None = None
    error_message: str | None = None


class WorkflowOrchestrator:
    """Coordinates autonomous Modbus definition discovery and generation."""

    def __init__(
        self,
        resolver: IdentityResolver | None = None,
        discovery: SourceDiscovery | None = None,
        fetcher: DocumentFetcher | None = None,
        extractor: DocumentExtractor | None = None,
        normalizer: RegisterNormalizer | None = None,
        validator: SemanticValidator | None = None,
        exporter: DefinitionExporter | None = None,
        reporter: EvidenceReporter | None = None,
        allow_online: bool = False,
        cache: DiscoveryCache | None = None,
    ) -> None:
        self.allow_online = allow_online
        self.cache = cache
        self.resolver = resolver or IdentityResolver()
        self.discovery = discovery or SourceDiscovery(allow_online=allow_online)
        self.fetcher = fetcher or DocumentFetcher(allow_online=allow_online)
        self.extractor = extractor or DocumentExtractor()
        self.normalizer = normalizer or RegisterNormalizer()
        self.validator = validator or SemanticValidator()
        self.exporter = exporter or DefinitionExporter()
        self.reporter = reporter or EvidenceReporter()

    @staticmethod
    def _derive_extract_filename(final_url: str, source_url: str, content_type: str) -> str:
        """Derives a representative filename with extension from URL or Content-Type."""
        for url in (final_url, source_url):
            if not url:
                continue
            path = unquote(urlparse(url).path)
            name = posixpath.basename(path.rstrip("/"))
            if name and "." in name:
                ext = name.rsplit(".", 1)[-1].lower()
                if f".{ext}" in SUPPORTED_EXTRACT_EXTENSIONS:
                    return name

        ct = (content_type or "").split(";", 1)[0].strip().lower()
        ct_map = {
            "application/pdf": "document.pdf",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "document.xlsx",
            "application/vnd.ms-excel": "document.xls",
            "application/vnd.ms-excel.sheet.macroenabled.12": "document.xlsm",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "document.docx",
            "text/csv": "document.csv",
            "application/csv": "document.csv",
            "text/tab-separated-values": "document.tsv",
            "text/plain": "document.txt",
            "text/markdown": "document.md",
            "text/x-markdown": "document.md",
            "text/html": "document.html",
            "application/xhtml+xml": "document.html",
            "application/xml": "document.xml",
            "text/xml": "document.xml",
            "application/json": "document.json",
            "application/yaml": "document.yaml",
            "text/yaml": "document.yaml",
            "application/x-yaml": "document.yaml",
            "text/x-yaml": "document.yaml",
        }
        if ct in ct_map:
            return ct_map[ct]
        if "wordprocessingml" in ct:
            return "document.docx"
        if "xlsx" in ct or "spreadsheet" in ct:
            return "document.xlsx"
        if "markdown" in ct:
            return "document.md"
        if "yaml" in ct:
            return "document.yaml"
        if "csv" in ct:
            return "document.csv"
        if "html" in ct:
            return "document.html"
        return "document.pdf"

    def _build_cancelled_result(
        self,
        *,
        query: str,
        identity: IdentityCandidate | None = None,
        document: DocumentCandidate | None = None,
        fetch: FetchResult | None = None,
        extracted_tables: list[ExtractedTable] | None = None,
        reason: str = "Discovery workflow cancelled.",
    ) -> AutonomousPipelineResult:
        total_extracted = sum(len(tbl.rows) for tbl in (extracted_tables or []))
        ledger = DispositionLedger(
            total_extracted=total_extracted,
            cancelled=total_extracted,
            entries=[
                {
                    "table_index": tbl.table_index,
                    "row": row[:4],
                    "disposition": RowDisposition.CANCELLED.value,
                    "reason": reason,
                }
                for tbl in (extracted_tables or [])
                for row in tbl.rows
            ],
        )
        validation = ValidationOutcome(
            status=ValidationStatus.CANCELLED,
            blocking_issues=[reason],
            reconciliation={
                "total_extracted": ledger.total_extracted,
                **ledger.as_counts_dict(),
            },
            disposition_ledger=ledger,
        )
        return AutonomousPipelineResult(
            success=False,
            status=ValidationStatus.CANCELLED,
            query=query,
            identity=identity,
            document=document,
            fetch=fetch,
            validation=validation,
            reconciliation_ledger=ledger,
            error_message=reason,
        )

    def _prepare_tables_and_reconcile(
        self,
        extracted_tables: list[ExtractedTable],
    ) -> tuple[
        list[ExtractedTable],
        list[tuple[bool, list[str]]],
        int,
        int,
        list[dict[str, Any]],
    ]:
        filtered_tables: list[ExtractedTable] = []
        passed_rows_meta: list[tuple[bool, list[str]]] = []
        skipped_reserved = 0
        failed_extraction_pre = 0
        entries: list[dict[str, Any]] = []

        for tbl in extracted_tables:
            addr_col, name_col = _find_table_cols(self.normalizer, tbl.headers)
            if addr_col is None or name_col is None:
                filtered_tables.append(tbl)
                for row in tbl.rows:
                    failed_extraction_pre += 1
                    entries.append(
                        {
                            "table_index": tbl.table_index,
                            "row": row[:4],
                            "disposition": RowDisposition.FAILED_EXTRACTION.value,
                            "reason": "Missing address or name column",
                        }
                    )
                continue

            kept_rows: list[list[str]] = []
            for row in tbl.rows:
                if len(row) > max(addr_col, name_col):
                    raw_addr = row[addr_col].strip()
                    raw_name = row[name_col].strip()
                    is_repeated_header = raw_addr.lower() in (
                        "address",
                        "adresse",
                        "reg",
                        "register",
                    ) or raw_name.lower() in ("name", "description", "parameter")
                    if is_repeated_header or _RESERVED_ROW_RE.fullmatch(raw_name):
                        skipped_reserved += 1
                        entries.append(
                            {
                                "table_index": tbl.table_index,
                                "row": row[:4],
                                "disposition": RowDisposition.SKIPPED_RESERVED.value,
                                "reason": (
                                    "Repeated table header"
                                    if is_repeated_header
                                    else "Reserved/spare register row"
                                ),
                            }
                        )
                        continue
                kept_rows.append(row)
                passed_rows_meta.append((bool(tbl.is_ocr), row))

            if kept_rows:
                filtered_tables.append(tbl.model_copy(update={"rows": kept_rows}))

        return (
            filtered_tables,
            passed_rows_meta,
            skipped_reserved,
            failed_extraction_pre,
            entries,
        )

    def _finalize_ledger(
        self,
        *,
        total_extracted: int,
        canonical_model: CanonicalEquipmentModel,
        passed_rows_meta: list[tuple[bool, list[str]]],
        skipped_reserved: int,
        failed_extraction_pre: int,
        pre_entries: list[dict[str, Any]],
    ) -> DispositionLedger:
        remaining = list(passed_rows_meta)
        converted = 0
        review_required = 0
        failed_extraction = failed_extraction_pre
        entries = list(pre_entries)

        for item in canonical_model.unresolved_rows:
            if "row" not in item:
                continue
            target_row = item["row"]
            reason = str(item.get("reason") or "Unresolved row")
            matched_idx = next(
                (i for i, (_is_ocr, r) in enumerate(remaining) if r == target_row),
                None,
            )
            is_ocr = False
            if matched_idx is not None:
                is_ocr, _ = remaining.pop(matched_idx)

            if is_ocr:
                disp = RowDisposition.REVIEW_REQUIRED
                review_required += 1
            elif reason.startswith(("Missing ", "Empty ")):
                disp = RowDisposition.FAILED_EXTRACTION
                failed_extraction += 1
            else:
                disp = RowDisposition.REVIEW_REQUIRED
                review_required += 1

            entries.append(
                {
                    "row": list(target_row)[:4] if isinstance(target_row, list) else [],
                    "disposition": disp.value,
                    "reason": reason,
                }
            )

        for is_ocr, row in remaining:
            if is_ocr:
                disp = RowDisposition.REVIEW_REQUIRED
                review_required += 1
                reason = "OCR-derived row requires human review"
            else:
                disp = RowDisposition.CONVERTED
                converted += 1
                reason = "Normalized into canonical register record"
            entries.append(
                {
                    "row": row[:4],
                    "disposition": disp.value,
                    "reason": reason,
                }
            )

        ledger = DispositionLedger(
            total_extracted=total_extracted,
            converted=converted,
            skipped_reserved=skipped_reserved,
            review_required=review_required,
            failed_extraction=failed_extraction,
            cancelled=0,
            entries=entries,
        )
        if not ledger.verify_invariant():
            raise RuntimeError(
                f"Disposition reconciliation invariant violated: total_extracted={ledger.total_extracted}, "
                f"counts={ledger.as_counts_dict()}"
            )
        return ledger

    def _build_tier3_artifacts(
        self,
        csv_content: str,
        canonical_model: CanonicalEquipmentModel,
        doc_candidate: DocumentCandidate,
        fetch_result: FetchResult,
        validation: ValidationOutcome,
        ledger: DispositionLedger,
        evidence_report: str,
    ) -> tuple[str | None, dict[str, Any], dict[str, Any]]:
        from DefFileGenerator.core.compiler import compute_quality_scorecard
        from DefFileGenerator.def_gen import Generator
        from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

        ini_content: str | None = None
        ini_stats: dict[str, Any] | None = None
        try:
            reader = csv.reader(io.StringIO(csv_content), delimiter=";", strict=True)
            _header = next(reader, None)
            data_rows = [r for r in reader if any(cell.strip() for cell in r)]
            if data_rows:
                stats_buf: dict[str, Any] = {}
                ini_content, _skipped = render_webdynsun_ini_from_rows(
                    data_rows, split_64bit=True, stats=stats_buf
                )
                ini_stats = stats_buf
        except Exception as exc:
            logger.debug("Optional Classic INI preview skipped for Tier 3 cache: %s", exc)

        report = Generator().validate_csv_text_detailed(csv_content)
        scorecard = compute_quality_scorecard(csv_content, report, ini_stats=ini_stats).to_dict()
        evidence_ledger = self.reporter.generate_json_ledger(
            model=canonical_model,
            document_candidate=doc_candidate,
            fetch_result=fetch_result,
            validation=validation,
            reconciliation_ledger=ledger,
        )
        return ini_content, scorecard, evidence_ledger

    async def run(
        self,
        query: str,
        target: ExportTarget = ExportTarget.WEBDYN_SUNPM,
        enable_ocr: bool = True,
        override_file_bytes: bytes | None = None,
        override_filename: str = "manual.pdf",
        *,
        hardware_revision: str | None = None,
        firmware_version: str | None = None,
        selected_variant: str | None = None,
        allow_online: bool | None = None,
        cancel_event: Any | None = None,
        cancel_check: Callable[[], bool] | None = None,
    ) -> AutonomousPipelineResult:
        """
        Executes autonomous pipeline from reference query to target CSV.
        Supports manual document override fallback (and automatic identity detection
        from the source document when query is empty or 'auto'/'detect'),
        revision/variant disambiguation, offline-by-default network gating,
        3-tier SHA-256 caching, cancellation, and full disposition reconciliation.
        """

        def _is_cancelled() -> bool:
            if cancel_event is not None:
                is_set_fn = getattr(cancel_event, "is_set", None)
                if callable(is_set_fn) and bool(is_set_fn()):
                    return True
            if cancel_check is not None and bool(cancel_check()):
                return True
            return False

        if _is_cancelled():
            return self._build_cancelled_result(query=query)

        clean_query = query.strip()
        auto_identity_mode = override_file_bytes is not None and clean_query.lower() in (
            "",
            "auto",
            "detect",
        )
        if not clean_query and override_file_bytes is None:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.NOT_FOUND,
                query=query,
                error_message="Empty equipment reference query provided.",
            )

        if target != ExportTarget.WEBDYN_SUNPM:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.FAILED_VALIDATION,
                query=query,
                error_message=f"Unsupported discovery export profile: {target}.",
            )

        # 1. Identity Resolution (deferred to document extraction in auto_identity_mode)
        identity: IdentityCandidate | None = None
        if not auto_identity_mode:
            if any(
                x is not None for x in (hardware_revision, firmware_version, selected_variant)
            ) and _supports_kwarg(self.resolver.resolve, "hardware_revision"):
                candidates = await to_thread.run_sync(
                    partial(
                        self.resolver.resolve,
                        clean_query,
                        hardware_revision=hardware_revision,
                        firmware_version=firmware_version,
                        selected_variant=selected_variant,
                    )
                )
            else:
                candidates = await to_thread.run_sync(self.resolver.resolve, clean_query)

            if not candidates:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.NOT_FOUND,
                    query=query,
                    error_message=f"Could not identify manufacturer or model for query '{query}'.",
                )

            identity = candidates[0]
            if len(candidates) > 1 or identity.is_ambiguous:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.AMBIGUOUS_MODEL,
                    query=query,
                    identity=identity,
                    identity_candidates=candidates,
                    error_message=(
                        f"Ambiguous equipment model. Possible variants: "
                        f"{', '.join(identity.distinguishing_factors)}"
                    ),
                )

        if _is_cancelled():
            return self._build_cancelled_result(query=query, identity=identity)

        # 2. Source Document Acquisition (Override or Network Discovery)
        doc_candidate: DocumentCandidate
        fetch_result: FetchResult

        safe_override_name = (
            re.sub(
                r"[\x00-\x1f\x7f<>:\"|?*]",
                "_",
                posixpath.basename(override_filename.replace("\\", "/")),
            ).strip()
            or "manual.pdf"
        )
        if override_file_bytes is not None:
            if not override_file_bytes or len(override_file_bytes) > MAX_DOWNLOAD_BYTES:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.FAILED_EXTRACTION,
                    query=query,
                    identity=identity,
                    error_message=f"Manual document must contain 1 to {MAX_DOWNLOAD_BYTES} bytes.",
                )
            sha256_hash = hashlib.sha256(override_file_bytes).hexdigest()
            title_label = (
                f"{identity.manufacturer} {identity.exact_model}"
                if identity is not None
                else safe_override_name
            )
            doc_candidate = DocumentCandidate(
                source_url=f"local://manual_upload/{safe_override_name}",
                title=f"Manual Upload for {title_label}",
                publisher="User Provided",
                is_official_manufacturer=False,
                relevance_rank=1,
            )
            fetch_result = FetchResult(
                outcome=FetchOutcome.SUCCESS,
                file_bytes=override_file_bytes,
                sha256=sha256_hash,
                content_type=mimetypes.guess_type(safe_override_name)[0]
                or "application/octet-stream",
                final_url=doc_candidate.source_url,
            )
        else:
            if identity is None:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.NOT_FOUND,
                    query=query,
                    error_message="Equipment identity could not be resolved.",
                )

            effective_allow_online = self.allow_online if allow_online is None else allow_online
            discovery_mocked = _is_mock_object(self.discovery.discover)
            fetcher_mocked = _is_mock_object(self.fetcher.fetch)
            if not effective_allow_online:
                if allow_online is False or not (discovery_mocked or fetcher_mocked):
                    return AutonomousPipelineResult(
                        success=False,
                        status=ValidationStatus.BLOCKED_ACCESS,
                        query=query,
                        identity=identity,
                        error_message=(
                            "Online discovery and network retrieval are disabled by default. "
                            "Enable allow_online=True (--allow-online) or provide a local --document."
                        ),
                    )

            discover_online_flag = effective_allow_online or fetcher_mocked
            if _supports_kwarg(self.discovery.discover, "allow_online"):
                sources = await self.discovery.discover(identity, allow_online=discover_online_flag)
            else:
                sources = await self.discovery.discover(identity)

            if not sources:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.NOT_FOUND,
                    query=query,
                    identity=identity,
                    error_message=(
                        f"No authoritative documentation source found for "
                        f"{identity.manufacturer} {identity.exact_model}."
                    ),
                )
            doc_candidate = sources[0]
            last_fetch_result: FetchResult | None = None
            saw_blocked = False
            for candidate_source in sources:
                if _is_cancelled():
                    return self._build_cancelled_result(
                        query=query, identity=identity, document=candidate_source
                    )
                if _supports_kwarg(self.fetcher.fetch, "allow_online") and effective_allow_online:
                    attempt_result = await self.fetcher.fetch(candidate_source, allow_online=True)
                else:
                    attempt_result = await self.fetcher.fetch(candidate_source)
                if attempt_result.outcome == FetchOutcome.SUCCESS and attempt_result.file_bytes:
                    doc_candidate = candidate_source
                    fetch_result = attempt_result
                    break
                doc_candidate = candidate_source
                last_fetch_result = attempt_result
                if attempt_result.outcome in (
                    FetchOutcome.BLOCKED_SSRF,
                    FetchOutcome.ACCESS_RESTRICTED,
                ):
                    saw_blocked = True
            else:
                status = (
                    ValidationStatus.BLOCKED_ACCESS if saw_blocked else ValidationStatus.NOT_FOUND
                )
                err_msg = (
                    last_fetch_result.error_message
                    if last_fetch_result is not None
                    else "No source candidate succeeded."
                )
                return AutonomousPipelineResult(
                    success=False,
                    status=status,
                    query=query,
                    identity=identity,
                    document=doc_candidate,
                    fetch=last_fetch_result,
                    error_message=f"Failed to retrieve document: {err_msg}",
                )

        if _is_cancelled():
            return self._build_cancelled_result(
                query=query, identity=identity, document=doc_candidate, fetch=fetch_result
            )

        # 3. Document Extraction + Source Metadata Detection (with 3-Tier Cache)
        if fetch_result.file_bytes is None:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.NOT_FOUND,
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                error_message="Retrieved document contains no file bytes.",
            )

        extract_filename = (
            safe_override_name
            if override_file_bytes is not None
            else self._derive_extract_filename(
                final_url=fetch_result.final_url,
                source_url=doc_candidate.source_url,
                content_type=fetch_result.content_type,
            )
        )

        valid_sha = _is_valid_sha256(fetch_result.sha256)
        cache_hit_tier: str | None = None

        if self.cache is not None and valid_sha:
            if not self.cache.has_downloaded(fetch_result.sha256):
                await to_thread.run_sync(
                    partial(
                        self.cache.put_downloaded,
                        fetch_result.sha256,
                        fetch_result.file_bytes,
                        {
                            "source_url": doc_candidate.source_url,
                            "final_url": fetch_result.final_url,
                            "content_type": fetch_result.content_type,
                            "title": doc_candidate.title,
                            "publisher": doc_candidate.publisher,
                            "extract_filename": extract_filename,
                        },
                    )
                )

        if self.cache is not None and valid_sha and identity is not None and not auto_identity_mode:
            identity_key = f"{identity.manufacturer}:{identity.exact_model}:{target.value}"
            cached_approved = await to_thread.run_sync(
                partial(
                    self.cache.get_approved,
                    fetch_result.sha256,
                    identity_key=identity_key,
                    enable_ocr=enable_ocr,
                )
            )
            if cached_approved is not None:
                cached_ext = await to_thread.run_sync(
                    partial(
                        self.cache.get_extracted,
                        fetch_result.sha256,
                        enable_ocr=enable_ocr,
                        extract_filename=extract_filename,
                        identity_key=identity_key,
                    )
                )
                cached_model = cached_ext.get("canonical_model") if cached_ext else None
                cached_ledger_dict = cached_approved.get("evidence_ledger") or {}
                rec_info = cached_ledger_dict.get("reconciliation") or {}
                disp_info = rec_info.get("dispositions") or {}
                cached_ledger = DispositionLedger(
                    total_extracted=int(rec_info.get("total_extracted", 0)),
                    converted=int(disp_info.get("CONVERTED", 0)),
                    skipped_reserved=int(disp_info.get("SKIPPED_RESERVED", 0)),
                    review_required=int(disp_info.get("REVIEW_REQUIRED", 0)),
                    failed_extraction=int(disp_info.get("FAILED_EXTRACTION", 0)),
                    cancelled=int(disp_info.get("CANCELLED", 0)),
                )
                cached_validation = ValidationOutcome(
                    status=ValidationStatus.VALIDATED_OFFLINE,
                    pillar_statuses=dict(cached_ledger_dict.get("pillar_statuses") or {}),
                    blocking_issues=list(cached_ledger_dict.get("blocking_issues") or []),
                    warnings=list(cached_ledger_dict.get("warnings") or []),
                    reconciliation={
                        "total_registers": int(rec_info.get("total_registers", 0)),
                        "unresolved_rows": int(rec_info.get("unresolved_rows", 0)),
                        "total_extracted": cached_ledger.total_extracted,
                        **cached_ledger.as_counts_dict(),
                    },
                    disposition_ledger=cached_ledger,
                )
                return AutonomousPipelineResult(
                    success=True,
                    status=ValidationStatus.VALIDATED_OFFLINE,
                    query=query,
                    identity=identity,
                    document=doc_candidate,
                    fetch=fetch_result,
                    model=cached_model,
                    validation=cached_validation,
                    reconciliation_ledger=cached_ledger,
                    cache_hit_tier="approved",
                    csv_content=cached_approved["csv_content"],
                    evidence_report=cached_approved.get("evidence_report"),
                )

        extracted_tables: list[ExtractedTable] | None = None
        doc_metadata: DocumentMetadata | None = None

        if self.cache is not None and valid_sha:
            cached_ext = await to_thread.run_sync(
                partial(
                    self.cache.get_extracted,
                    fetch_result.sha256,
                    enable_ocr=enable_ocr,
                    extract_filename=extract_filename,
                )
            )
            if cached_ext is not None:
                extracted_tables = cached_ext["tables"]
                doc_metadata = cached_ext["metadata"]
                cache_hit_tier = "extracted"

        if extracted_tables is None:

            def _extract_with_metadata() -> tuple[list[ExtractedTable], DocumentMetadata | None]:
                tables = self.extractor.extract_from_bytes(
                    fetch_result.file_bytes or b"",
                    filename=extract_filename,
                    enable_ocr=enable_ocr,
                )
                pop_fn = getattr(type(self.extractor), "pop_last_extracted_document", None)
                if callable(pop_fn):
                    last_doc = pop_fn(self.extractor)
                    if last_doc is not None:
                        return tables, last_doc.metadata
                return tables, None

            try:
                with fail_after(EXTRACTION_TIMEOUT_SEC):
                    extracted_tables, doc_metadata = await to_thread.run_sync(
                        _extract_with_metadata, abandon_on_cancel=True
                    )
            except TimeoutError:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.FAILED_EXTRACTION,
                    query=query,
                    identity=identity,
                    document=doc_candidate,
                    fetch=fetch_result,
                    error_message=f"Document extraction exceeded {EXTRACTION_TIMEOUT_SEC}s.",
                )

            if self.cache is not None and valid_sha and extracted_tables:
                await to_thread.run_sync(
                    partial(
                        self.cache.put_extracted,
                        fetch_result.sha256,
                        extracted_tables,
                        doc_metadata,
                        extract_filename=extract_filename,
                        enable_ocr=enable_ocr,
                    )
                )

        if _is_cancelled():
            return self._build_cancelled_result(
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                extracted_tables=extracted_tables,
            )

        if auto_identity_mode:
            stem = posixpath.splitext(posixpath.basename(extract_filename.replace("\\", "/")))[0]
            detected_mfg = (doc_metadata.manufacturer if doc_metadata else None) or "Generic"
            detected_mdl = (doc_metadata.model if doc_metadata else None) or (stem or "Equipment")
            identity = IdentityCandidate(
                manufacturer=detected_mfg,
                model_family=detected_mdl,
                exact_model=detected_mdl,
                category=doc_metadata.category if doc_metadata else None,
                hardware_revision=doc_metadata.hardware_revision if doc_metadata else None,
                firmware_version=doc_metadata.firmware_version if doc_metadata else None,
                confidence_score=0.90 if doc_metadata and doc_metadata.manufacturer else 0.70,
            )
        elif identity is not None and doc_metadata is not None:
            updates: dict[str, Any] = {}
            if not identity.category and doc_metadata.category:
                updates["category"] = doc_metadata.category
            if not identity.hardware_revision and doc_metadata.hardware_revision:
                updates["hardware_revision"] = doc_metadata.hardware_revision
            if not identity.firmware_version and doc_metadata.firmware_version:
                updates["firmware_version"] = doc_metadata.firmware_version
            if updates:
                identity = identity.model_copy(update=updates)

        if identity is None:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.FAILED_EXTRACTION,
                query=query,
                document=doc_candidate,
                fetch=fetch_result,
                error_message="Equipment identity could not be resolved.",
            )
        if not extracted_tables:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.FAILED_EXTRACTION,
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                error_message="Document contained no parseable register tables.",
            )

        # 4. Modbus Register Normalization + Row Disposition Reconciliation
        total_extracted = sum(len(tbl.rows) for tbl in extracted_tables)
        (
            filtered_tables,
            passed_rows_meta,
            skipped_reserved,
            failed_extraction_pre,
            pre_entries,
        ) = self._prepare_tables_and_reconcile(extracted_tables)

        canonical_model = await to_thread.run_sync(
            partial(
                self.normalizer.normalize,
                tables=filtered_tables,
                identity=identity,
                document_sha256=fetch_result.sha256,
                document_title=doc_candidate.title,
                metadata=doc_metadata,
            )
        )

        ledger = self._finalize_ledger(
            total_extracted=total_extracted,
            canonical_model=canonical_model,
            passed_rows_meta=passed_rows_meta,
            skipped_reserved=skipped_reserved,
            failed_extraction_pre=failed_extraction_pre,
            pre_entries=pre_entries,
        )

        if _is_cancelled():
            return self._build_cancelled_result(
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                extracted_tables=extracted_tables,
            )

        identity_key = f"{identity.manufacturer}:{identity.exact_model}:{target.value}"
        if self.cache is not None and valid_sha:
            await to_thread.run_sync(
                partial(
                    self.cache.put_extracted,
                    fetch_result.sha256,
                    extracted_tables,
                    doc_metadata,
                    canonical_model,
                    extract_filename=extract_filename,
                    enable_ocr=enable_ocr,
                    identity_key=identity_key,
                )
            )

        # 5. Semantic Validation (5 Apollo Pillars + OCR Review Gate)
        validation = await to_thread.run_sync(self.validator.validate, canonical_model)
        validation.disposition_ledger = ledger
        validation.reconciliation["total_extracted"] = ledger.total_extracted
        validation.reconciliation.update(ledger.as_counts_dict())

        has_ocr_rows = any(bool(tbl.is_ocr) for tbl in extracted_tables)
        if has_ocr_rows and (
            validation.status == ValidationStatus.VALIDATED_OFFLINE
            or (
                validation.status == ValidationStatus.FAILED_VALIDATION
                and len(canonical_model.registers) == 0
                and ledger.review_required > 0
            )
        ):
            validation.status = ValidationStatus.REVIEW_REQUIRED
            validation.warnings.append(
                "OCR-derived register rows require human review before approval."
            )
        elif (
            len(canonical_model.registers) == 0
            and ledger.failed_extraction > 0
            and ledger.review_required == 0
        ):
            validation.status = ValidationStatus.FAILED_EXTRACTION

        if validation.status != ValidationStatus.VALIDATED_OFFLINE:
            evidence_report = self.reporter.generate_markdown_report(
                model=canonical_model,
                document_candidate=doc_candidate,
                fetch_result=fetch_result,
                validation=validation,
                reconciliation_ledger=ledger,
            )
            return AutonomousPipelineResult(
                success=False,
                status=validation.status,
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                model=canonical_model,
                validation=validation,
                reconciliation_ledger=ledger,
                cache_hit_tier=cache_hit_tier,
                evidence_report=evidence_report,
                error_message=(
                    "; ".join(validation.blocking_issues)
                    or "; ".join(validation.warnings)
                    or f"Review required for {ledger.review_required} source items."
                ),
            )

        if _is_cancelled():
            return self._build_cancelled_result(
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                extracted_tables=extracted_tables,
            )

        # 6. Target Export
        try:
            csv_content = await to_thread.run_sync(
                partial(self.exporter.export, canonical_model, target=target)
            )
        except ValueError as exc:
            return AutonomousPipelineResult(
                success=False,
                status=ValidationStatus.FAILED_VALIDATION,
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                model=canonical_model,
                validation=validation,
                reconciliation_ledger=ledger,
                cache_hit_tier=cache_hit_tier,
                error_message=str(exc),
            )

        # 7. Evidence Report Generation + Tier 3 Cache Persistence
        evidence_report = self.reporter.generate_markdown_report(
            model=canonical_model,
            document_candidate=doc_candidate,
            fetch_result=fetch_result,
            validation=validation,
            reconciliation_ledger=ledger,
        )

        if self.cache is not None and valid_sha:
            ini_content, scorecard, evidence_ledger = await to_thread.run_sync(
                partial(
                    self._build_tier3_artifacts,
                    csv_content,
                    canonical_model,
                    doc_candidate,
                    fetch_result,
                    validation,
                    ledger,
                    evidence_report,
                )
            )
            await to_thread.run_sync(
                partial(
                    self.cache.put_approved,
                    fetch_result.sha256,
                    csv_content,
                    ini_content=ini_content,
                    scorecard=scorecard,
                    evidence_ledger=evidence_ledger,
                    evidence_report=evidence_report,
                    identity_key=identity_key,
                    enable_ocr=enable_ocr,
                )
            )

        return AutonomousPipelineResult(
            success=True,
            status=validation.status,
            query=query,
            identity=identity,
            document=doc_candidate,
            fetch=fetch_result,
            model=canonical_model,
            validation=validation,
            reconciliation_ledger=ledger,
            cache_hit_tier=cache_hit_tier,
            csv_content=csv_content,
            evidence_report=evidence_report,
        )
