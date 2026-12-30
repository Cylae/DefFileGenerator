"""Result dataclasses for live fingerprinting, SunSpec scan, and verify-live."""

from __future__ import annotations

import math
from dataclasses import asdict, dataclass, field
from typing import Any, Literal

from DefFileGenerator.virtual_lab.modbus_transport import TargetIdentity


@dataclass(frozen=True)
class AddressProbeSpec:
    """Signature register expectation used to fingerprint N vs N+1 vs N-1 addressing."""

    fc: int
    address: int
    dtype: str = "U16"
    expected_value: float | int | None = None
    expected_range: tuple[float, float] | None = None
    tolerance: float = 1e-3
    label: str = ""


@dataclass(frozen=True)
class AddressFingerprintResult:
    """Result of probing candidate address offset deltas (0, -1, 1)."""

    detected_convention: str
    offset_delta: int | None
    confidence: float
    evidence: list[str] = field(default_factory=list)
    candidate_scores: dict[int, float] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "detected_convention": self.detected_convention,
            "offset_delta": self.offset_delta,
            "confidence": self.confidence,
            "evidence": list(self.evidence),
            "candidate_scores": {str(k): v for k, v in self.candidate_scores.items()},
        }


@dataclass(frozen=True)
class EndiannessFingerprintResult:
    """Result of evaluating ABCD/CDAB/BADC/DCBA byte orders on a live register tuple."""

    detected_byte_order: str | None
    confidence: float
    decoded_candidates: dict[str, float | None] = field(default_factory=dict)
    evidence: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "detected_byte_order": self.detected_byte_order,
            "confidence": self.confidence,
            "decoded_candidates": dict(self.decoded_candidates),
            "evidence": list(self.evidence),
        }


@dataclass(frozen=True)
class DiscoveredSunSpecModel:
    """Metadata for one live SunSpec model discovered in the (ModelID, Length) chain."""

    model_id: int
    start_addr: int
    payload_addr: int
    length: int
    name: str
    description: str
    category: str
    point_count: int
    known_model: bool
    points: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class SunSpecDiscoveryResult:
    """Live SunSpec discovery scan summary."""

    found: bool
    fc: int | None
    base_address: int | None
    models: list[DiscoveredSunSpecModel] = field(default_factory=list)
    terminated: bool = False
    truncated: bool = False
    max_models_reached: bool = False
    scanned_bases: list[int] = field(default_factory=list)
    evidence: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "found": self.found,
            "fc": self.fc,
            "base_address": self.base_address,
            "models": [m.to_dict() for m in self.models],
            "terminated": self.terminated,
            "truncated": self.truncated,
            "max_models_reached": self.max_models_reached,
            "scanned_bases": list(self.scanned_bases),
            "evidence": list(self.evidence),
        }


@dataclass(frozen=True)
class LiveRegisterCheck:
    """Single-register read/decode outcome produced by verify_live_definition()."""

    index: int
    name: str
    tag: str
    fc: int
    address: int
    dtype: str
    raw_words: list[int]
    value: float | None
    scaled_value: float | None
    unit: str
    status: Literal["ok", "non_finite", "read_error", "skipped"]
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "name": self.name,
            "tag": self.tag,
            "fc": self.fc,
            "address": self.address,
            "dtype": self.dtype,
            "raw_words": list(self.raw_words),
            "value": (
                self.value if (self.value is not None and math.isfinite(self.value)) else None
            ),
            "scaled_value": (
                self.scaled_value
                if (self.scaled_value is not None and math.isfinite(self.scaled_value))
                else None
            ),
            "unit": self.unit,
            "status": self.status,
            "error": self.error,
        }


@dataclass(frozen=True)
class LiveVerifyReport:
    """Read-only live commissioning verification report for a WebdynSunPM CSV."""

    csv_path: str
    target: TargetIdentity
    passed: bool
    checked_count: int
    ok_count: int
    skipped_count: int
    read_errors: int
    non_finite_count: int
    checks: list[LiveRegisterCheck] = field(default_factory=list)
    address_fingerprint: AddressFingerprintResult | None = None
    endianness_fingerprint: EndiannessFingerprintResult | None = None
    diagnostics: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "csv_path": self.csv_path,
            "target": asdict(self.target),
            "passed": self.passed,
            "checked_count": self.checked_count,
            "ok_count": self.ok_count,
            "skipped_count": self.skipped_count,
            "read_errors": self.read_errors,
            "non_finite_count": self.non_finite_count,
            "checks": [c.to_dict() for c in self.checks],
            "address_fingerprint": (
                self.address_fingerprint.to_dict() if self.address_fingerprint is not None else None
            ),
            "endianness_fingerprint": (
                self.endianness_fingerprint.to_dict()
                if self.endianness_fingerprint is not None
                else None
            ),
            "diagnostics": list(self.diagnostics),
        }
