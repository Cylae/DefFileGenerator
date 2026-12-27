"""Domain pack: PV Inverters (rated power, MPPT/string/bus DC, R_ISO, TOT, TEMP_INT)."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution


def match_pv_inverter(low: str, equipment_type: str = "Inverter") -> TagAttribution | None:
    """Match PV inverter DC inputs, rated power, insulation resistance, runtime, and internal temp."""
    eq_low = equipment_type.lower()

    if (
        re.search(
            r"\b(?:nominal|rated|nenn)\s+(?:active\s+)?power\b|\bnennleistung\b|"
            r"\beding\s*gonglv\b|\bpotencia\s+nominal\b|\bpotenza\s+nominale\b",
            low,
        )
        or re.search(
            r"\bpuissance\s+(?:active\s+)?(?:assignee|nominale)\b|\b(?:wmaxoutrtg|plimit)\b|"
            r"\bmaximum\s+(?:possible\s+)?(?:continuous\s+|permanent\s+)?active\s+power\b",
            low,
        )
        or any(k in low for k in ("plant capacity",))
        or low.strip()
        in (
            "nominal power",
            "rated power",
            "p_rated",
            "prated",
            "nennleistung",
            "eding gonglv",
            "puissance nominale",
            "potencia nominal",
            "potenza nominale",
        )
    ):
        return TagAttribution(
            tag="P_RATED",
            confidence=0.95,
            evidence="Matched rated/nominal active power label",
            source_rule="pack:pv_inverter:p_rated",
        )

    if re.search(
        r"\b(?:nominal|rated|nenn)\s+reactive\s+power\b|\bq_rated\b|\bqrated\b|"
        r"\bpuissance\s+reactive\s+nominale\b|\bpotencia\s+reactiva\s+nominal\b",
        low,
    ):
        return TagAttribution(
            tag="Q_RATED",
            confidence=0.94,
            evidence="Matched rated/nominal reactive power label",
            source_rule="pack:pv_inverter:q_rated",
        )

    # MPPT / DC Input channels
    m_dc_inp = (
        re.search(r"\bmppt\s*(\d+)", low)
        or re.search(
            r"\b(?:entree|entrada|ingresso)\s*(?:courant|tension|puissance|corriente|tension|potencia|corrente|tensione|potenza)?\s*dc_?(\d+)",
            low,
        )
        or re.search(r"\bdc\s*(?:input|entree|entrada|ingresso)\s*(\d+)", low)
        or re.search(r"\bdc_?in_?(\d+)", low)
    )
    if m_dc_inp:
        idx = m_dc_inp.group(1)
        if any(
            k in low for k in ("current", "courant", "corriente", "corrente", "strom", "dianliu")
        ) or re.search(r"\bi_", low):
            return TagAttribution(
                tag=f"I_DC_MPPT_{idx}",
                confidence=0.93,
                evidence=f"Matched MPPT {idx} DC current input",
                source_rule="pack:pv_inverter:mppt_current",
            )
        if any(
            k in low for k in ("voltage", "tension", "tensione", "spannung", "dianya")
        ) or re.search(r"\b[uv]_", low):
            return TagAttribution(
                tag=f"U_DC_MPPT_{idx}",
                confidence=0.93,
                evidence=f"Matched MPPT {idx} DC voltage input",
                source_rule="pack:pv_inverter:mppt_voltage",
            )
        if any(
            k in low for k in ("power", "puissance", "potencia", "potenza", "leistung", "gonglv")
        ) or re.search(r"\bp_", low):
            return TagAttribution(
                tag=f"P_DC_MPPT_{idx}",
                confidence=0.93,
                evidence=f"Matched MPPT {idx} DC power input",
                source_rule="pack:pv_inverter:mppt_power",
            )

    # PV String channels
    m_str = re.search(r"\b(?:pv|string|chaine|strang|cadena|stringa)\s*(\d+)", low)
    if m_str:
        idx = m_str.group(1)
        if any(
            k in low for k in ("current", "courant", "corriente", "corrente", "strom", "dianliu")
        ) or re.search(r"\bi_", low):
            return TagAttribution(
                tag=f"I_DC_STRING_{idx}",
                confidence=0.92,
                evidence=f"Matched PV string {idx} DC current",
                source_rule="pack:pv_inverter:string_current",
            )
        if any(
            k in low for k in ("voltage", "tension", "tensione", "spannung", "dianya")
        ) or re.search(r"\b[uv]_", low):
            return TagAttribution(
                tag=f"U_DC_STRING_{idx}",
                confidence=0.92,
                evidence=f"Matched PV string {idx} DC voltage",
                source_rule="pack:pv_inverter:string_voltage",
            )

    # DC Pole-to-Earth voltages
    if re.search(r"\b(?:u_dc_ne|dc\s+negative.*earth|pv-\s*(?:to)?\s*(?:earth|ground))\b", low):
        return TagAttribution(
            tag="U_DC_NE",
            confidence=0.90,
            evidence="Matched DC negative-pole to earth voltage",
            source_rule="pack:pv_inverter:u_dc_ne",
        )
    if re.search(r"\b(?:u_dc_pe|dc\s+positive.*earth|pv\+\s*(?:to)?\s*(?:earth|ground))\b", low):
        return TagAttribution(
            tag="U_DC_PE",
            confidence=0.90,
            evidence="Matched DC positive-pole to earth voltage",
            source_rule="pack:pv_inverter:u_dc_pe",
        )

    # Total DC bus voltage / current / power
    if (
        (
            bool(
                re.search(
                    r"(?:\b[iuvp]_?dc\b|\bdc\b|\bdc(?:bus|voltage|current|power|link|input))",
                    low,
                )
            )
            and not re.search(
                r"\b(?:dc_?\d+|mppt\s*\d+|string\s*\d+|pv\s*\d+|entree\s+(?:\S+\s+){0,4}dc)\b",
                low,
            )
        )
        or re.search(r"\bbus\b", low) is not None
        or "circuit intermediaire" in low
        or "zwischenkreis" in low
        or "gleichspannung" in low
        or "gleichstrom" in low
        or "zhiliu" in low
        or re.search(r"\bcourant\s+continu\b", low) is not None
        or re.search(r"\btension\s+continue?\b", low) is not None
        or re.search(r"\bcorriente\s+continua\b", low) is not None
        or re.search(r"\btension\s+continua\b", low) is not None
        or re.search(r"\bcorrente\s+continua\b", low) is not None
        or re.search(r"\btensione\s+continua\b", low) is not None
    ):
        if any(
            k in low
            for k in (
                "voltage",
                "tension",
                "tensione",
                "gleichspannung",
                "spannung",
                "dianya",
            )
        ) or re.search(r"\b[uv]_?dc\b", low):
            return TagAttribution(
                tag="U_DC",
                confidence=0.93,
                evidence="Matched DC bus/total DC voltage",
                source_rule="pack:pv_inverter:u_dc",
            )
        if any(
            k in low
            for k in (
                "current",
                "courant",
                "corriente",
                "corrente",
                "gleichstrom",
                "strom",
                "dianliu",
            )
        ) or re.search(r"\bi_?dc\b", low):
            return TagAttribution(
                tag="I_DC",
                confidence=0.93,
                evidence="Matched DC bus/total DC current",
                source_rule="pack:pv_inverter:i_dc",
            )
        if any(
            k in low
            for k in (
                "power",
                "puissance",
                "potencia",
                "potenza",
                "leistung",
                "gonglv",
            )
        ) or re.search(r"\bp_?dc\b", low):
            return TagAttribution(
                tag="P_DC",
                confidence=0.93,
                evidence="Matched total DC power",
                source_rule="pack:pv_inverter:p_dc",
            )

    # Insulation resistance
    if any(
        k in low
        for k in (
            "insulation",
            "isolement",
            "r_iso",
            "isolation",
            "aislamiento",
            "isolamento",
            "isolationswiderstand",
            "jueyuan dianzu",
        )
    ) and not any(
        bad in low for bad in ("fault", "alarm", "error", "warning", "defaut", "fallo", "guasto")
    ):
        return TagAttribution(
            tag="R_ISO",
            confidence=0.93,
            evidence="Matched PV/inverter insulation resistance label",
            source_rule="pack:pv_inverter:r_iso",
        )

    # Total operating time
    if any(
        k in low
        for k in (
            "total operating time",
            "temps de service",
            "betriebsstunden",
            "horas de funcionamiento",
            "ore di funzionamento",
            "tiempo de funcionamiento",
            "tempo di funzionamento",
        )
    ):
        return TagAttribution(
            tag="TOT",
            confidence=0.90,
            evidence="Matched total operating time label",
            source_rule="pack:pv_inverter:tot",
        )

    # Internal inverter/cabinet temperature (not battery)
    if (
        any(k in low for k in ("temperature", "temp", "temperatur", "temperatura", "wendu"))
        and eq_low not in ("battery", "bess")
        and not any(b in low for b in ("battery", "batterie", "bateria", "batteria", "dianchi"))
        and any(
            k in low
            for k in (
                "internal",
                "interne",
                "interieure",
                "interna",
                "interno",
                "innen",
                "neibu",
                "cabinet",
                "inverter",
                "heatsink",
                "kuehlkoerper",
                "kuhlkorper",
                "radiateur",
                "control board",
                "board",
            )
        )
    ):
        return TagAttribution(
            tag="TEMP_INT",
            confidence=0.92,
            evidence="Matched internal inverter/cabinet/heatsink temperature",
            source_rule="pack:pv_inverter:temp_int",
        )

    return None


__all__ = ["match_pv_inverter"]
