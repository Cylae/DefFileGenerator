"""Domain pack: HVAC, Heat Pumps, Chillers, and Thermal Ventilation systems."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution


def match_hvac_thermal(low: str, equipment_type: str = "Other") -> TagAttribution | None:
    """Match HVAC/heat-pump outdoor/humidity/pressure registers and guard hydronic loops."""
    _ = equipment_type

    # Guard HVAC hydronic / circuit temperatures and compressor speeds from ambient/grid tags
    if any(
        g in low
        for g in (
            "supply temp",
            "return temp",
            "flow temp",
            "hot water",
            "dhw",
            "boiler",
            "condenser",
            "evaporator",
            "dew point",
            "comfort temp",
            "eco temp",
            "set temp",
            "set room temp",
            "set flow temp",
            "calculated supply",
            "ret tmp",
            "rettmp",
            "heating curve",
            "degree minutes",
            "degreeminutes",
            "compressor frequency",
            "fan speed",
        )
    ):
        return TagAttribution(
            tag="",
            confidence=0.0,
            evidence="Guarded HVAC hydronic/compressor register against ambient/grid false positive",
            source_rule="pack:hvac_thermal:guard",
        )

    if re.search(
        r"\b(?:outdoor\s*temp(?:erature)?|outside\s*temp(?:erature)?|aussentemperatur|"
        r"temperature\s+exterieure|temperatura\s+exterior|temperatura\s+esterna)\b",
        low,
    ):
        return TagAttribution(
            tag="TEMP_AMB",
            confidence=0.94,
            evidence="Matched HVAC outdoor/ambient temperature label",
            source_rule="pack:hvac_thermal:temp_amb",
        )

    if any(
        k in low
        for k in (
            "relative humidity",
            "humidite relative",
            "luftfeuchtigkeit",
            "humedad relativa",
            "umidita relativa",
        )
    ):
        return TagAttribution(
            tag="HUMIDITY",
            confidence=0.94,
            evidence="Matched HVAC relative humidity label",
            source_rule="pack:hvac_thermal:humidity",
        )

    if any(
        k in low
        for k in (
            "barometric pressure",
            "atmospheric pressure",
            "pression atmospherique",
            "luftdruck",
            "presion atmosferica",
            "pressione atmosferica",
        )
    ):
        return TagAttribution(
            tag="PRESSURE",
            confidence=0.92,
            evidence="Matched HVAC/weather atmospheric pressure label",
            source_rule="pack:hvac_thermal:pressure",
        )

    return None


__all__ = ["match_hvac_thermal"]
