"""IR v3 type aliases, mapping tables, and numeric validators."""

from __future__ import annotations

import re
from typing import Annotated, Any, Literal

from pydantic import BeforeValidator

from DefFileGenerator.discovery.models import (
    Endianness,
    RegisterDataType,
)

IR_SCHEMA_VERSION: Literal["3.0"] = "3.0"

AddressConvention = Literal[
    "none",
    "auto",
    "modicon5",
    "modicon6",
    "one_based",
    "documented_0_based",
    "inferred_1_based",
]
IREndianness = Literal["ABCD", "CDAB", "BADC", "DCBA"]
IRRegisterSpace = Literal["coil", "discrete_input", "holding_register", "input_register"]
DiscoveryRole = Literal["measurement", "alarm", "event", "param", "command", "reserved"]
IRDisposition = Literal["VALIDATED", "REVIEW_REQUIRED", "SKIPPED", "FAILED"]

_VALID_IR_DATA_TYPE_RE = re.compile(
    r"^(U8|I8|U16|I16|U32|I32|U64|I64|F32|F64|BITS|BITFIELD16|BITFIELD32|STRING|STR[1-9][0-9]*|RAW|IP|IPV6|MAC)$"
)
_BYTE_ORDER_SUFFIX_RE = re.compile(r"_(WB|W|B)$", re.IGNORECASE)

ENDIANNESS_TO_DISCOVERY: dict[IREndianness, Endianness] = {
    "ABCD": Endianness.BIG_ENDIAN,
    "CDAB": Endianness.LITTLE_ENDIAN,
    "BADC": Endianness.MID_BIG_ENDIAN,
    "DCBA": Endianness.MID_LITTLE_ENDIAN,
}

DISCOVERY_TO_ENDIANNESS: dict[Endianness, IREndianness] = {
    Endianness.BIG_ENDIAN: "ABCD",
    Endianness.LITTLE_ENDIAN: "CDAB",
    Endianness.MID_BIG_ENDIAN: "BADC",
    Endianness.MID_LITTLE_ENDIAN: "DCBA",
}

IR_TYPE_TO_DISCOVERY: dict[str, RegisterDataType] = {
    "U8": RegisterDataType.U16,
    "I8": RegisterDataType.S16,
    "U16": RegisterDataType.U16,
    "I16": RegisterDataType.S16,
    "U32": RegisterDataType.U32,
    "I32": RegisterDataType.S32,
    "U64": RegisterDataType.U64,
    "I64": RegisterDataType.S64,
    "F32": RegisterDataType.FLOAT32,
    "F64": RegisterDataType.FLOAT64,
    "BITS": RegisterDataType.BITFIELD16,
    "BITFIELD16": RegisterDataType.BITFIELD16,
    "BITFIELD32": RegisterDataType.BITFIELD32,
    "STRING": RegisterDataType.STRING,
    "RAW": RegisterDataType.STRING,
    "IP": RegisterDataType.U32,
    "IPV6": RegisterDataType.STRING,
    "MAC": RegisterDataType.U64,
}

DISCOVERY_TYPE_TO_IR: dict[RegisterDataType, str] = {
    RegisterDataType.U16: "U16",
    RegisterDataType.S16: "I16",
    RegisterDataType.U32: "U32",
    RegisterDataType.S32: "I32",
    RegisterDataType.U64: "U64",
    RegisterDataType.S64: "I64",
    RegisterDataType.FLOAT32: "F32",
    RegisterDataType.FLOAT64: "F64",
    RegisterDataType.STRING: "STRING",
    RegisterDataType.BITFIELD16: "BITFIELD16",
    RegisterDataType.BITFIELD32: "BITFIELD32",
}

SPACE_TO_FC: dict[IRRegisterSpace, int] = {
    "coil": 1,
    "discrete_input": 2,
    "holding_register": 3,
    "input_register": 4,
}

FC_TO_SPACE: dict[int, IRRegisterSpace] = {
    1: "coil",
    2: "discrete_input",
    3: "holding_register",
    4: "input_register",
}

WEBDYN_ACTION_TO_ROLE: dict[str, DiscoveryRole] = {
    "0": "reserved",
    "1": "command",
    "2": "measurement",
    "4": "measurement",
    "6": "measurement",
    "7": "measurement",
    "8": "param",
    "9": "alarm",
    "10": "param",
}

ROLE_TO_WEBDYN_ACTION: dict[DiscoveryRole, str] = {
    "measurement": "4",
    "alarm": "9",
    "event": "4",
    "param": "8",
    "command": "1",
    "reserved": "0",
}

DISCOVERY_ACTION_TO_ROLE: dict[int, DiscoveryRole] = {
    1: "alarm",
    2: "event",
    3: "param",
    4: "measurement",
}

ROLE_TO_DISCOVERY_ACTION: dict[DiscoveryRole, int] = {
    "alarm": 1,
    "event": 2,
    "param": 3,
    "command": 3,
    "measurement": 4,
    "reserved": 4,
}


def _reject_bool(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean value is not permitted for numeric IR field")
    return value


StrictInt = Annotated[int, BeforeValidator(_reject_bool)]
StrictFloat = Annotated[float, BeforeValidator(_reject_bool)]

_EXPECTED_WORD_COUNTS: dict[str, int] = {
    "U8": 1,
    "I8": 1,
    "U16": 1,
    "I16": 1,
    "BITS": 1,
    "BITFIELD16": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "BITFIELD32": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "IPV6": 8,
}
