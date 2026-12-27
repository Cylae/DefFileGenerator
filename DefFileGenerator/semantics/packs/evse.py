"""Domain pack: Electric Vehicle Supply Equipment (EVSE / Wallbox / DC Fast Charger)."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution

_EVSE_CONTEXT_TERMS: tuple[str, ...] = (
    "evse",
    "charger",
    "charging",
    "wallbox",
    "borne",
    "ladestation",
    "cargador",
    "colonnina",
    "connector",
    "socket",
    "cable",
    "rfid",
    "session",
)


def match_evse(low: str, equipment_type: str = "Other") -> TagAttribution | None:
    """Match EVSE-specific registers and guard charger limits/locks against false AC tags."""
    eq_low = equipment_type.lower()
    has_evse_ctx = eq_low in ("evse", "charger") or any(k in low for k in _EVSE_CONTEXT_TERMS)
    if not has_evse_ctx:
        return None

    # Guard charger limit, lock, cable, and RFID registers so they never match I_AC/P_AC
    if any(
        g in low
        for g in (
            "current limit",
            "max current",
            "max hardware",
            "settable max current",
            "failsafe current",
            "failsafe timeout",
            "socket lock",
            "cable state",
            "connector type",
            "rfid",
            "unlock",
        )
    ):
        return TagAttribution(
            tag="",
            confidence=0.0,
            evidence="Guarded EVSE limit/lock/RFID register against AC telemetry false positive",
            source_rule="pack:evse:guard",
        )

    if any(
        k in low
        for k in (
            "start charging",
            "enable charging",
            "enable / disable charging",
            "demarrer charge",
            "iniciar carga",
            "avvia ricarica",
            "laden starten",
        )
    ):
        return TagAttribution(
            tag="CMD_ON",
            confidence=0.92,
            evidence="Matched EVSE start/enable charging command",
            source_rule="pack:evse:cmd_on",
        )

    if any(
        k in low
        for k in (
            "stop charging",
            "disable charging",
            "arreter charge",
            "detener carga",
            "arresta ricarica",
            "laden stoppen",
        )
    ):
        return TagAttribution(
            tag="CMD_OFF",
            confidence=0.92,
            evidence="Matched EVSE stop/disable charging command",
            source_rule="pack:evse:cmd_off",
        )

    if re.search(
        r"\b(?:charging\s+state|station\s+state|evse\s+state|evse\s+status|etat\s+chargeur|estado\s+cargador|stato\s+ricarica)\b",
        low,
    ):
        return TagAttribution(
            tag="STATE",
            confidence=0.90,
            evidence="Matched EVSE charging/station operating state",
            source_rule="pack:evse:state",
        )

    if any(k in low for k in ("evse error", "charger error", "charger fault", "evse fault")):
        return TagAttribution(
            tag="FAULT_CODE",
            confidence=0.92,
            evidence="Matched EVSE error/fault code",
            source_rule="pack:evse:fault_code",
        )

    if any(
        k in low
        for k in (
            "session charged energy",
            "current session energy",
            "session energy",
            "energie session",
            "energia sesion",
            "energia sessione",
        )
    ):
        return TagAttribution(
            tag="E_DAY",
            confidence=0.88,
            evidence="Matched EVSE session/daily charged energy",
            source_rule="pack:evse:session_energy",
        )

    if (
        any(
            k in low
            for k in (
                "energy delivered",
                "total charged energy",
                "charged energy",
                "total energy delivered",
            )
        )
        and "session" not in low
    ):
        return TagAttribution(
            tag="E_TOT",
            confidence=0.90,
            evidence="Matched EVSE total delivered energy",
            source_rule="pack:evse:total_energy",
        )

    if any(k in low for k in ("ev soc", "vehicle soc", "car soc", "charging soc")):
        return TagAttribution(
            tag="SOC",
            confidence=0.90,
            evidence="Matched EV battery state of charge",
            source_rule="pack:evse:soc",
        )

    return None


__all__ = ["match_evse"]
