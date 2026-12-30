"""Canonical Modbus Intermediate Representation v3 (IR v3).

Provides a 3-layer intermediate representation separating:
1. Source Facts (`SourceFact`): immutable extraction provenance.
2. Normalized Protocol Semantics (`IRRegister`, `IRModel`, `TagAttribution`).
3. Target Lowering Contract (`validate_ir_schema`, `ir_to_webdyn_rows`, and
   lossless adapters to/from `CanonicalEquipmentModel` and extracted rows).

Implementation lives in cohesive sibling modules; this module remains the
stable public import path.
"""

from __future__ import annotations

from DefFileGenerator.core.ir_adapters import (
    canonical_model_from_ir as canonical_model_from_ir,
)
from DefFileGenerator.core.ir_adapters import (
    ir_from_canonical_model as ir_from_canonical_model,
)
from DefFileGenerator.core.ir_ingest import _source_row_identity as _source_row_identity
from DefFileGenerator.core.ir_ingest import ir_from_csv_text as ir_from_csv_text
from DefFileGenerator.core.ir_ingest import ir_from_extracted_rows as ir_from_extracted_rows
from DefFileGenerator.core.ir_models import IRModel as IRModel
from DefFileGenerator.core.ir_models import IRRegister as IRRegister
from DefFileGenerator.core.ir_models import SourceFact as SourceFact
from DefFileGenerator.core.ir_models import TagAttribution as TagAttribution
from DefFileGenerator.core.ir_parse import (
    _extract_endianness_and_base_type as _extract_endianness_and_base_type,
)
from DefFileGenerator.core.ir_parse import _infer_action_and_role as _infer_action_and_role
from DefFileGenerator.core.ir_parse import _parse_address_parts as _parse_address_parts
from DefFileGenerator.core.ir_parse import _pick_field as _pick_field
from DefFileGenerator.core.ir_schema import load_ir_schema_v3 as load_ir_schema_v3
from DefFileGenerator.core.ir_schema import validate_ir_schema as validate_ir_schema
from DefFileGenerator.core.ir_types import _BYTE_ORDER_SUFFIX_RE as _BYTE_ORDER_SUFFIX_RE
from DefFileGenerator.core.ir_types import _EXPECTED_WORD_COUNTS as _EXPECTED_WORD_COUNTS
from DefFileGenerator.core.ir_types import _VALID_IR_DATA_TYPE_RE as _VALID_IR_DATA_TYPE_RE
from DefFileGenerator.core.ir_types import DISCOVERY_ACTION_TO_ROLE as DISCOVERY_ACTION_TO_ROLE
from DefFileGenerator.core.ir_types import DISCOVERY_TO_ENDIANNESS as DISCOVERY_TO_ENDIANNESS
from DefFileGenerator.core.ir_types import DISCOVERY_TYPE_TO_IR as DISCOVERY_TYPE_TO_IR
from DefFileGenerator.core.ir_types import ENDIANNESS_TO_DISCOVERY as ENDIANNESS_TO_DISCOVERY
from DefFileGenerator.core.ir_types import FC_TO_SPACE as FC_TO_SPACE
from DefFileGenerator.core.ir_types import IR_SCHEMA_VERSION as IR_SCHEMA_VERSION
from DefFileGenerator.core.ir_types import IR_TYPE_TO_DISCOVERY as IR_TYPE_TO_DISCOVERY
from DefFileGenerator.core.ir_types import ROLE_TO_DISCOVERY_ACTION as ROLE_TO_DISCOVERY_ACTION
from DefFileGenerator.core.ir_types import ROLE_TO_WEBDYN_ACTION as ROLE_TO_WEBDYN_ACTION
from DefFileGenerator.core.ir_types import SPACE_TO_FC as SPACE_TO_FC
from DefFileGenerator.core.ir_types import WEBDYN_ACTION_TO_ROLE as WEBDYN_ACTION_TO_ROLE
from DefFileGenerator.core.ir_types import AddressConvention as AddressConvention
from DefFileGenerator.core.ir_types import DiscoveryRole as DiscoveryRole
from DefFileGenerator.core.ir_types import IRDisposition as IRDisposition
from DefFileGenerator.core.ir_types import IREndianness as IREndianness
from DefFileGenerator.core.ir_types import IRRegisterSpace as IRRegisterSpace
from DefFileGenerator.core.ir_types import StrictFloat as StrictFloat
from DefFileGenerator.core.ir_types import StrictInt as StrictInt
from DefFileGenerator.core.ir_types import _reject_bool as _reject_bool
from DefFileGenerator.core.ir_webdyn import ir_to_webdyn_rows as ir_to_webdyn_rows

__all__ = [
    "DISCOVERY_ACTION_TO_ROLE",
    "DISCOVERY_TO_ENDIANNESS",
    "DISCOVERY_TYPE_TO_IR",
    "ENDIANNESS_TO_DISCOVERY",
    "FC_TO_SPACE",
    "IRModel",
    "IRRegister",
    "IR_SCHEMA_VERSION",
    "IR_TYPE_TO_DISCOVERY",
    "ROLE_TO_DISCOVERY_ACTION",
    "ROLE_TO_WEBDYN_ACTION",
    "SPACE_TO_FC",
    "SourceFact",
    "TagAttribution",
    "WEBDYN_ACTION_TO_ROLE",
    "canonical_model_from_ir",
    "ir_from_canonical_model",
    "ir_from_csv_text",
    "ir_from_extracted_rows",
    "ir_to_webdyn_rows",
    "load_ir_schema_v3",
    "validate_ir_schema",
]
