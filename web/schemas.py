"""Pydantic request and response schemas for the WebdynSunPM Studio API."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field, StrictFloat, StrictInt

LibrarySource = Literal["production", "definitions", "supplementary"]


class HealthResponse(BaseModel):
    status: str
    version: str
    stats: dict[str, Any] = Field(default_factory=dict)


class ValidationIssueItem(BaseModel):
    line: int
    severity: str
    code: str
    field: str
    message: str


class ConvertResponse(BaseModel):
    success: bool
    is_valid: bool
    filename: str
    register_count: int
    extracted_count: int
    preview: list[dict[str, Any]]
    csv_content: str
    issues: list[ValidationIssueItem]
    stats: dict[str, Any]
    sunspec_generated: bool = False
    sunspec_files: list[dict[str, Any]] = Field(default_factory=list)
    sunspec_reason: str | None = None
    scorecard: dict[str, Any] | None = None
    ini_content: str | None = None
    ini_filename: str | None = None
    ini_stats: dict[str, Any] | None = None
    packing_breakdown: dict[str, Any] | None = None
    loopback: dict[str, Any] | None = None
    exported_targets: dict[str, list[dict[str, Any]]] = Field(default_factory=dict)


class BatchConvertItemResponse(BaseModel):
    filename: str
    success: bool
    is_valid: bool = False
    output_filename: str | None = None
    register_count: int = 0
    extracted_count: int = 0
    csv_content: str = ""
    ini_content: str | None = None
    ini_filename: str | None = None
    scorecard: dict[str, Any] | None = None
    error: str | None = None


class BatchConvertResponse(BaseModel):
    success: bool
    total_files: int
    succeeded: int
    failed: int
    results: list[BatchConvertItemResponse] = Field(default_factory=list)


class InspectResponse(BaseModel):
    success: bool
    filename: str
    category: str
    manufacturer: str
    model: str
    size_kb: float
    register_count: int
    pillars_valid: bool
    pillar_issues: list[str] = Field(default_factory=list)
    header: dict[str, str] = Field(default_factory=dict)
    registers: list[dict[str, Any]] = Field(default_factory=list)
    csv_content: str = ""
    scorecard: dict[str, Any] | None = None
    packing_breakdown: dict[str, Any] | None = None


class WiringPlateItem(BaseModel):
    filename: str
    title: str
    category: str
    image_url: str


class WiringPlatesCatalogResponse(BaseModel):
    success: bool
    count: int
    plates: list[WiringPlateItem] = Field(default_factory=list)


class WiringRangeResponse(BaseModel):
    success: bool
    filename: str
    manufacturer: str
    model: str
    range_image_url: str | None = None
    range_image_filename: str | None = None
    has_range_diagram: bool = False
    hd_plates: list[WiringPlateItem] = Field(default_factory=list)


class CompanionIniResponse(BaseModel):
    success: bool
    filename: str
    exists: bool
    ini_filename: str | None = None
    verified: bool = False
    issues: list[str] = Field(default_factory=list)
    request_count: int = 0
    variable_count: int = 0
    requests: list[dict[str, str]] = Field(default_factory=list)
    variables: list[dict[str, str]] = Field(default_factory=list)
    omitted_64bit_registers: list[dict[str, str]] = Field(default_factory=list)
    raw_preview: str = ""
    packing_breakdown: dict[str, Any] | None = None


class RegisterEditItem(BaseModel):
    index: StrictInt | None = None
    reg_type: str = "3"
    address: StrictInt | str
    data_type: str = "U16"
    operation: str = ""
    name: str
    tag: str = ""
    factor: str | StrictFloat = "1.000000"
    offset: str | StrictFloat = "0.000000"
    unit: str = ""
    action: str = "4"


class RevalidateDefinitionRequest(BaseModel):
    filename: str
    forced_write: str = ""
    protocol: str = "Modbus"
    category: str = "Inverter"
    manufacturer: str = "Vendor"
    model: str = "Model"
    registers: list[RegisterEditItem]
    auto_tag: bool = True


class RevalidateDefinitionResponse(BaseModel):
    success: bool
    is_valid: bool
    filename: str
    register_count: int
    issues: list[str] = Field(default_factory=list)
    pillars: dict[str, bool] = Field(default_factory=dict)
    csv_content: str
    preview: list[dict[str, Any]] = Field(default_factory=list)
    scorecard: dict[str, Any] | None = None
    packing_breakdown: dict[str, Any] | None = None


class SunSpecTargetItem(BaseModel):
    prefix: str
    manufacturer: str
    model_name: str
    profile: str
    topology: str
    model_ids: list[int]
    base_address: int
    common_model_length: int
    functional_scope: str
    filename: str


class SunSpecEvaluateResponse(BaseModel):
    success: bool
    should_generate: bool
    is_skipped: bool
    is_forced: bool
    reason: str
    detected_models: list[int] = Field(default_factory=list)
    detected_profiles: list[str] = Field(default_factory=list)
    targets: list[SunSpecTargetItem] = Field(default_factory=list)


class SunSpecGenerateResponse(BaseModel):
    success: bool
    filename: str
    register_count: int
    is_valid: bool
    issues: list[str] = Field(default_factory=list)
    csv_content: str
    preview: list[dict[str, Any]] = Field(default_factory=list)
    scorecard: dict[str, Any] | None = None
    packing_breakdown: dict[str, Any] | None = None


class ValidateResponse(BaseModel):
    filename: str
    valid: bool
    register_count: int
    issues: list[ValidationIssueItem]
    stats: dict[str, Any]


class TagResponse(BaseModel):
    success: bool
    filename: str
    tags_updated: int
    updated_count: int
    register_count: int
    total_registers: int
    preview: list[dict[str, Any]]
    csv_content: str
    stats: dict[str, Any]


class AuditResponse(BaseModel):
    success: bool
    filename: str
    valid: bool
    is_valid: bool
    register_count: int
    stats: dict[str, Any]
    error_count: int
    warning_count: int
    info_count: int
    errors: list[dict[str, Any]]
    warnings: list[dict[str, Any]]
    infos: list[dict[str, Any]]
    issues: list[dict[str, Any]]
    fix_applied: dict[str, Any] | None = None
    csv_content: str | None = None
    fixed_csv_content: str | None = None
    pillars_valid: bool = True
    pillar_issues: list[str] = Field(default_factory=list)


class PillarsResponse(BaseModel):
    success: bool
    filename: str
    is_valid: bool
    issues: list[str]
    pillars: dict[str, bool]
    register_count: int
    stats: dict[str, Any]


class LibraryItem(BaseModel):
    filename: str
    relative_path: str
    prefix: str
    category: str
    manufacturer: str
    model: str
    size_kb: float
    registers: int = 0
    pillars_valid: bool = True
    deployment_warning: str = ""
    source: str = "production"


class DiscoveryLookupRequest(BaseModel):
    query: str
    target: str = "webdyn_sunpm"
    target_format: str | None = None
    enable_ocr: bool = True
    ocr_fallback: bool | None = None

    def get_target(self) -> str:
        return self.target_format or self.target

    def get_enable_ocr(self) -> bool:
        if self.ocr_fallback is not None:
            return self.ocr_fallback
        return self.enable_ocr


class DiscoveryResponse(BaseModel):
    success: bool
    status: str
    query: str
    manufacturer: str | None = None
    model: str | None = None
    document_title: str | None = None
    document_url: str | None = None
    document_sha256: str | None = None
    register_count: int = 0
    csv_content: str | None = None
    evidence_report: str | None = None
    error_message: str | None = None
    preview: list[dict[str, Any]] = Field(default_factory=list)
    identity: dict[str, Any] | None = None
    document: dict[str, Any] | None = None
    fetch: dict[str, Any] | None = None
    validation: dict[str, Any] | None = None


class CommitRequest(BaseModel):
    message: str
    author: str | None = None
    path: str = "production"
    tag: str | None = None


class RestoreRequest(BaseModel):
    commit_id: str
    target_dir: str = "production"
    file_name: str | None = None


class CatalogEntryItem(BaseModel):
    manufacturer: str
    model: str
    prefix: str
    category: str
    filename: str
    relative_path: str
    ini_relative_path: str | None = None
    has_ini: bool = False
    registers: int = 0
    size_kb: float = 0.0
    source_documents: list[str] = Field(default_factory=list)
    provenance_status: str = "legacy_unlinked"
    deployment_warning: str = ""


class CatalogSearchResponse(BaseModel):
    catalog_dir: str
    total_definitions: int
    matched_count: int
    manufacturers_count: int
    entries: list[CatalogEntryItem]


class CatalogVerifyIssueItem(BaseModel):
    relative_path: str
    pillar_issues: list[str] = Field(default_factory=list)
    ini_issues: list[str] = Field(default_factory=list)


class CatalogVerifyResponse(BaseModel):
    catalog_dir: str
    total_csvs: int
    valid_csvs: int
    invalid_csvs: int
    missing_inis: int
    stale_inis: int
    invalid_inis: int
    passed: bool
    issues: list[CatalogVerifyIssueItem] = Field(default_factory=list)


class SourcesVerifyResponse(BaseModel):
    sources_dir: str
    manifest_documents: int
    verified_documents: int
    missing_files: list[str] = Field(default_factory=list)
    hash_mismatches: list[str] = Field(default_factory=list)
    unindexed_files: list[str] = Field(default_factory=list)
    missing_definitions: list[str] = Field(default_factory=list)
    passed: bool


class DefinitionDiffRequest(BaseModel):
    left_source: LibrarySource | None = None
    left_filename: str | None = None
    left_relative_path: str | None = None
    left_csv: str | None = None
    right_source: LibrarySource | None = None
    right_filename: str | None = None
    right_relative_path: str | None = None
    right_csv: str | None = None


class DefinitionDiffResponse(BaseModel):
    success: bool
    left_label: str
    right_label: str
    summary: dict[str, int] = Field(default_factory=dict)
    header_changed: bool = False
    old_header: str = ""
    new_header: str = ""
    added_registers: list[dict[str, Any]] = Field(default_factory=list)
    removed_registers: list[dict[str, Any]] = Field(default_factory=list)
    modified_registers: list[dict[str, Any]] = Field(default_factory=list)
    line_diff: list[dict[str, Any]] = Field(default_factory=list)


class CatalogQualityEntry(BaseModel):
    filename: str
    relative_path: str
    source: str
    manufacturer: str
    model: str
    prefix: str
    register_count: int
    score: int
    grade: str
    dimensions: dict[str, int] = Field(default_factory=dict)
    tag_coverage_pct: float = 0.0
    canonical_tag_pct: float = 0.0
    ini_packing_efficiency_pct: float | None = None


class CatalogQualityResponse(BaseModel):
    success: bool
    catalog_dir: str
    total_definitions: int
    average_score: float
    average_tag_coverage_pct: float
    grade_distribution: dict[str, int] = Field(default_factory=dict)
    entries: list[CatalogQualityEntry] = Field(default_factory=list)


class LabFaultSpec(BaseModel):
    mode: str = "none"
    fc: StrictInt | None = None
    address: StrictInt | None = None
    unit_id: StrictInt | None = None
    trigger_on_call: StrictInt = Field(default=1, ge=1, le=100)
    repeat: StrictInt | None = Field(default=1, ge=1, le=20)
    delay_s: StrictFloat | StrictInt = 0.1


class LabSimulateRequest(BaseModel):
    source: LibrarySource | None = None
    filename: str | None = None
    relative_path: str | None = None
    csv_content: str | None = None
    unit_id: StrictInt = 1
    max_registers: StrictInt = 100
    verify_ini: bool = True
    fault: LabFaultSpec | None = None


class LabSimulateResponse(BaseModel):
    success: bool
    passed: bool
    label: str
    host: str = "127.0.0.1"
    port: int = 0
    unit_id: int = 1
    csv_signals_verified: int = 0
    ini_signals_verified: int = 0
    skipped_non_numeric: int = 0
    skipped_count: int = 0
    mismatches: list[str] = Field(default_factory=list)
    fault_mode: str = "none"
    fault_events: list[dict[str, Any]] = Field(default_factory=list)
    sample_values: dict[str, Any] = Field(default_factory=dict)


__all__ = [
    "AuditResponse",
    "BatchConvertItemResponse",
    "BatchConvertResponse",
    "CatalogEntryItem",
    "CatalogQualityEntry",
    "CatalogQualityResponse",
    "CatalogSearchResponse",
    "CatalogVerifyIssueItem",
    "CatalogVerifyResponse",
    "CommitRequest",
    "CompanionIniResponse",
    "ConvertResponse",
    "DefinitionDiffRequest",
    "DefinitionDiffResponse",
    "DiscoveryLookupRequest",
    "DiscoveryResponse",
    "HealthResponse",
    "InspectResponse",
    "LabFaultSpec",
    "LabSimulateRequest",
    "LabSimulateResponse",
    "LibraryItem",
    "LibrarySource",
    "PillarsResponse",
    "RegisterEditItem",
    "RestoreRequest",
    "RevalidateDefinitionRequest",
    "RevalidateDefinitionResponse",
    "SourcesVerifyResponse",
    "SunSpecEvaluateResponse",
    "SunSpecGenerateResponse",
    "SunSpecTargetItem",
    "TagResponse",
    "ValidateResponse",
    "ValidationIssueItem",
    "WiringPlateItem",
    "WiringPlatesCatalogResponse",
    "WiringRangeResponse",
]
