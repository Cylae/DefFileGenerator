"""
Workflow Orchestrator for Autonomous Modbus Discovery.
Coordinates end-to-end execution across identity resolution, source discovery,
secure document fetching, extraction, normalization, validation, and export.
"""

from __future__ import annotations

import hashlib
import logging
import mimetypes
import posixpath
import re
from functools import partial
from urllib.parse import unquote, urlparse

from anyio import fail_after, to_thread
from pydantic import BaseModel

from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
from DefFileGenerator.discovery.document_extractor import DocumentExtractor, ExtractedTable
from DefFileGenerator.discovery.document_fetcher import MAX_DOWNLOAD_BYTES, DocumentFetcher
from DefFileGenerator.discovery.evidence_reporter import EvidenceReporter
from DefFileGenerator.discovery.identity_resolver import IdentityResolver
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    DocumentCandidate,
    ExportTarget,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    ValidationOutcome,
    ValidationStatus,
)
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from DefFileGenerator.discovery.semantic_validator import SemanticValidator
from DefFileGenerator.discovery.source_discovery import SourceDiscovery

logger = logging.getLogger(__name__)
EXTRACTION_TIMEOUT_SEC = 60.0


class AutonomousPipelineResult(BaseModel):
    success: bool
    status: ValidationStatus
    query: str
    identity: IdentityCandidate | None = None
    document: DocumentCandidate | None = None
    fetch: FetchResult | None = None
    model: CanonicalEquipmentModel | None = None
    validation: ValidationOutcome | None = None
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
    ) -> None:
        self.resolver = resolver or IdentityResolver()
        self.discovery = discovery or SourceDiscovery()
        self.fetcher = fetcher or DocumentFetcher()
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
                if ext in (
                    "pdf",
                    "xlsx",
                    "xls",
                    "xlsm",
                    "csv",
                    "tsv",
                    "txt",
                    "html",
                    "htm",
                    "xml",
                    "json",
                ):
                    return name

        ct = (content_type or "").split(";", 1)[0].strip().lower()
        ct_map = {
            "application/pdf": "document.pdf",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "document.xlsx",
            "application/vnd.ms-excel": "document.xls",
            "text/csv": "document.csv",
            "application/csv": "document.csv",
            "text/tab-separated-values": "document.tsv",
            "text/plain": "document.txt",
            "text/html": "document.html",
            "application/xhtml+xml": "document.html",
            "application/xml": "document.xml",
            "text/xml": "document.xml",
            "application/json": "document.json",
        }
        if ct in ct_map:
            return ct_map[ct]
        if "xlsx" in ct or "spreadsheet" in ct:
            return "document.xlsx"
        if "csv" in ct:
            return "document.csv"
        if "html" in ct:
            return "document.html"
        return "document.pdf"

    async def run(
        self,
        query: str,
        target: ExportTarget = ExportTarget.WEBDYN_SUNPM,
        enable_ocr: bool = True,
        override_file_bytes: bytes | None = None,
        override_filename: str = "manual.pdf",
    ) -> AutonomousPipelineResult:
        """
        Executes autonomous pipeline from reference query to target CSV.
        Supports manual document override fallback (and automatic identity detection
        from the source document when query is empty or 'auto'/'detect').
        """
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
                    error_message=f"Ambiguous equipment model. Possible variants: {', '.join(identity.distinguishing_factors)}",
                )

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
            sources = await self.discovery.discover(identity)
            if not sources:
                return AutonomousPipelineResult(
                    success=False,
                    status=ValidationStatus.NOT_FOUND,
                    query=query,
                    identity=identity,
                    error_message=f"No authoritative documentation source found for {identity.manufacturer} {identity.exact_model}.",
                )
            doc_candidate = sources[0]
            last_fetch_result: FetchResult | None = None
            saw_blocked = False
            for candidate_source in sources:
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

        # 3. Document Extraction + Source Metadata Detection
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
        from DefFileGenerator.discovery.metadata_detector import DocumentMetadata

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
            if not identity.category and doc_metadata.category:
                identity = identity.model_copy(update={"category": doc_metadata.category})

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

        # 4. Modbus Register Normalization
        canonical_model = await to_thread.run_sync(
            partial(
                self.normalizer.normalize,
                tables=extracted_tables,
                identity=identity,
                document_sha256=fetch_result.sha256,
                document_title=doc_candidate.title,
                metadata=doc_metadata,
            )
        )

        # 5. Semantic Validation (5 Apollo Pillars)
        validation = await to_thread.run_sync(self.validator.validate, canonical_model)
        if validation.status != ValidationStatus.VALIDATED_OFFLINE:
            return AutonomousPipelineResult(
                success=False,
                status=validation.status,
                query=query,
                identity=identity,
                document=doc_candidate,
                fetch=fetch_result,
                model=canonical_model,
                validation=validation,
                error_message=(
                    "; ".join(validation.blocking_issues)
                    or f"Review required for {len(canonical_model.unresolved_rows)} unresolved source items."
                ),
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
                error_message=str(exc),
            )

        # 7. Evidence Report Generation
        evidence_report = self.reporter.generate_markdown_report(
            model=canonical_model,
            document_candidate=doc_candidate,
            fetch_result=fetch_result,
            validation=validation,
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
            csv_content=csv_content,
            evidence_report=evidence_report,
        )
