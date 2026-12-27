"""Domain pack: Battery Energy Storage Systems (BESS) & Battery Management Systems (BMS)."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution


def match_bess_bms(low: str, equipment_type: str = "Battery") -> TagAttribution | None:
    """Match BESS/BMS telemetry (SOC, SOH, cell voltage/temp bounds, rack DC, battery commands)."""
    eq_low = equipment_type.lower()
    has_bess_ctx = eq_low in ("battery", "bess") or any(
        k in low for k in ("battery", "batterie", "bateria", "batteria", "bms", "dianchi", "bess")
    )

    if any(
        k in low
        for k in ("cmd_battery", "battery command", "bms charge command", "bms discharge command")
    ):
        return TagAttribution(
            tag="CMD_BATTERY",
            confidence=0.92,
            evidence="Matched BESS battery control command",
            source_rule="pack:bess_bms:cmd_battery",
        )

    if has_bess_ctx or re.search(
        r"\b(?:state\s+of\s+(?:charge|health)|etat\s+de\s+(?:charge|sante)|"
        r"estado\s+de\s+(?:carga|salud)|stato\s+di\s+(?:carica|salute)|"
        r"ladezustand|alterungszustand|gesundheitszustand|"
        r"shengyu\s*dianliang|jiankang\s*zhuangtai)\b",
        low,
    ):
        if re.search(
            r"\b(?:state\s+of\s+charge|soc|charge\s+state|etat\s+de\s+charge|"
            r"estado\s+de\s+carga|stato\s+di\s+carica|ladezustand|"
            r"shengyu\s*dianliang|dianchi\s*dianliang)\b",
            low,
        ):
            return TagAttribution(
                tag="SOC",
                confidence=0.95,
                evidence="Matched BESS battery State of Charge (SOC)",
                source_rule="pack:bess_bms:soc",
            )
        if re.search(
            r"\b(?:state\s+of\s+health|soh|etat\s+de\s+sante|sante|"
            r"estado\s+de\s+salud|stato\s+di\s+salute|alterungszustand|"
            r"gesundheitszustand|jiankang\s*zhuangtai)\b",
            low,
        ):
            return TagAttribution(
                tag="SOH",
                confidence=0.95,
                evidence="Matched BESS battery State of Health (SOH)",
                source_rule="pack:bess_bms:soh",
            )

    # Cell voltage extrema
    if any(
        k in low
        for k in (
            "u_cell_max",
            "v_cell_max",
            "max cell voltage",
            "cell max voltage",
            "maximum cell voltage",
            "tension cellule max",
            "maximale zellspannung",
            "tension maxima de celda",
            "tensione massima cella",
        )
    ):
        return TagAttribution(
            tag="U_CELL_MAX",
            confidence=0.94,
            evidence="Matched BMS maximum cell voltage",
            source_rule="pack:bess_bms:u_cell_max",
        )
    if any(
        k in low
        for k in (
            "u_cell_min",
            "v_cell_min",
            "min cell voltage",
            "cell min voltage",
            "minimum cell voltage",
            "tension cellule min",
            "minimale zellspannung",
            "tension minima de celda",
            "tensione minima cella",
        )
    ):
        return TagAttribution(
            tag="U_CELL_MIN",
            confidence=0.94,
            evidence="Matched BMS minimum cell voltage",
            source_rule="pack:bess_bms:u_cell_min",
        )

    # Battery temperature extrema and pack temperature
    if any(k in low for k in ("temperature", "temp", "temperatur", "temperatura", "wendu")):
        if has_bess_ctx and any(
            k in low for k in ("max", "maximum", "highest", "maximale", "massima", "maxima")
        ):
            return TagAttribution(
                tag="TEMP_MAX",
                confidence=0.92,
                evidence="Matched BESS maximum cell/pack temperature",
                source_rule="pack:bess_bms:temp_max",
            )
        if has_bess_ctx and any(
            k in low for k in ("min", "minimum", "lowest", "minimale", "minima")
        ):
            return TagAttribution(
                tag="TEMP_MIN",
                confidence=0.92,
                evidence="Matched BESS minimum cell/pack temperature",
                source_rule="pack:bess_bms:temp_min",
            )
        if has_bess_ctx and not any(
            other in low
            for other in (
                "ambient",
                "ambiante",
                "umgebung",
                "internal",
                "interne",
                "cabinet",
                "heatsink",
                "inverter",
                "module",
                "panel",
            )
        ):
            return TagAttribution(
                tag="TEMP",
                confidence=0.93,
                evidence="Matched BESS battery pack/cell temperature",
                source_rule="pack:bess_bms:temp",
            )

    return None


__all__ = ["match_bess_bms"]
