"""
Autonomous Modbus Discovery & Definition Generation Package.
Implements identity resolution, controlled secure document retrieval,
canonical intermediate representation, Modbus semantic normalization,
and target-certified definition compilation.
"""

from DefFileGenerator.discovery.cache import DiscoveryCache
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    DispositionLedger,
    DocumentCandidate,
    Endianness,
    ExportTarget,
    FetchOutcome,
    FetchResult,
    IdentityCandidate,
    ProtocolTransport,
    ProvenanceRecord,
    RegisterDataType,
    RegisterSpace,
    RowDisposition,
    ValidationOutcome,
    ValidationStatus,
)

__all__ = [
    "CanonicalEquipmentModel",
    "CanonicalRegisterRecord",
    "DiscoveryCache",
    "DispositionLedger",
    "DocumentCandidate",
    "Endianness",
    "ExportTarget",
    "FetchOutcome",
    "FetchResult",
    "IdentityCandidate",
    "ProtocolTransport",
    "ProvenanceRecord",
    "RegisterDataType",
    "RegisterSpace",
    "RowDisposition",
    "ValidationOutcome",
    "ValidationStatus",
]
