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
    loopback: dict[str, Any] | None = None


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


__all__ = [
    "AuditResponse",
    "CatalogEntryItem",
    "CatalogSearchResponse",
    "CatalogVerifyIssueItem",
    "CatalogVerifyResponse",
    "CommitRequest",
    "CompanionIniResponse",
    "ConvertResponse",
    "DiscoveryLookupRequest",
    "DiscoveryResponse",
    "HealthResponse",
    "InspectResponse",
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
