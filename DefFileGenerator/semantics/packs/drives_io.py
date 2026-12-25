"""Domain pack: Variable Frequency Drives (VFDs / Motor Drives) and Industrial I/O."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution


def match_drives_io(low: str, equipment_type: str = "Other") -> TagAttribution | None:
    """Match VFD drive registers and guard generic industrial I/O channels."""
    _ = equipment_type

    # Guard generic digital/analog I/O channels so they don't match unrelated physical tags
    if re.search(
        r"\b(?:di\s+value|do\s+value|ao\s+value|ai\s+value|di\s+event\s+status|ao\s+status|"
        r"type\s+code\s+channel|startup\s+value|safety\s+value|clear\s+gcl|efb\s+data\s+i/o|"
        r"bus\s+reference|main\s+actual\s+value|control\s+word)\b",
        low,
    ):
        return TagAttribution(
            tag="",
            confidence=0.0,
            evidence="Guarded generic industrial I/O or drive control-word register",
            source_rule="pack:drives_io:guard",
        )

    if any(
        k in low
        for k in (
            "dc link voltage",
            "dc-link voltage",
            "tension bus dc",
            "zwischenkreisspannung",
            "tension enlace cc",
            "tensione bus cc",
        )
    ):
        return TagAttribution(
            tag="U_DC",
            confidence=0.93,
            evidence="Matched VFD DC-link bus voltage",
            source_rule="pack:drives_io:u_dc",
        )

    if any(
        k in low
        for k in (
            "heatsink temp",
            "heatsink temperature",
            "igbt temperature",
            "drive internal temperature",
            "kuhlkorpertemperatur",
            "temperature radiateur",
        )
    ):
        return TagAttribution(
            tag="TEMP_INT",
            confidence=0.93,
            evidence="Matched VFD heatsink/IGBT internal temperature",
            source_rule="pack:drives_io:temp_int",
        )

    if re.search(r"\b(?:status\s+word|drive\s+status)\b", low):
        return TagAttribution(
            tag="STATE",
            confidence=0.90,
            evidence="Matched VFD status word",
            source_rule="pack:drives_io:state",
        )

    if any(k in low for k in ("drive fault", "alarm word", "fault word")):
        return TagAttribution(
            tag="FAULT_CODE",
            confidence=0.89,
            evidence="Matched VFD alarm/fault word",
            source_rule="pack:drives_io:fault_code",
        )

    return None


__all__ = ["match_drives_io"]
