"""Explainable semantic rule orchestrator for SunPM tags, actions, and Modbus FCs."""

from __future__ import annotations

import re
from collections.abc import Callable

from .metrology import validate_tag_metrology
from .packs import (
    infer_action_code,
    match_bess_bms,
    match_command,
    match_drives_io,
    match_evse,
    match_hvac_thermal,
    match_identity_and_status,
    match_meters_pq,
    match_pv_inverter,
    match_weather_sensors,
    parse_function_code_from_text,
)
from .tags import (
    PER_PHASE_TERMS,
    PHASE_TO_PHASE_TERMS,
    SCALE_FACTOR_RE,
    DatasetKnowledge,
    TagAttribution,
    clean_variable_key,
    clean_variable_label,
    is_canonical_sunpm_tag,
    is_non_ac_current_name,
    is_non_ac_voltage_name,
    is_non_freq_measurement_name,
    is_non_power_measurement_name,
    normalize_multilingual_text,
    normalize_tag_to_sunpm,
)


def _filter_learned_tag(
    learned: str,
    variable_name: str,
    knowledge: DatasetKnowledge | None,
    active_kb: DatasetKnowledge | None,
) -> str:
    low = normalize_multilingual_text(variable_name)
    if learned == "CMD_P_ENA" and "wmaxlim" in low and "ena" not in low:
        return ""
    if learned in ("CMD_P_AC_SET_PERCENT", "CMD_Q_AC_SET_PERCENT") and any(
        u in low for u in ("kw", " w", "[w]", "(w)", "kvar", "var", "abs")
    ):
        return ""
    if learned in ("CMD_P_AC_SET_ABS", "CMD_Q_AC_SET_ABS") and any(
        u in low for u in ("%", "pct", "percent", "pourcent", "percentage", "porcentaje")
    ):
        return ""
    if learned in ("U_AC_1", "U_AC_2", "U_AC_3", "U_AC") and any(
        k in low for k in PHASE_TO_PHASE_TERMS
    ):
        return ""
    if learned in ("S_AC", "P_AC", "Q_AC", "FREQ", "PF"):
        if any(
            cmd in low
            for cmd in (
                "setpoint",
                "set point",
                "command",
                "commande",
                "consigne",
                "consigna",
                "setting",
                "limitation",
                "limit",
                "limite",
                "target",
                "write",
                "cmd",
            )
        ):
            return ""
        if learned == "PF" and any(
            ex in low
            for ex in (
                "type",
                "excitation",
                "mode",
                "timeout",
                "filtre",
                "taux",
                "retombee",
                "declenchement",
                "nominal",
                "sensibilite",
            )
        ):
            return ""
        if any(ph in low for ph in PER_PHASE_TERMS):
            return ""
    if learned in (
        "PF_1",
        "PF_2",
        "PF_3",
        "P_AC_1",
        "P_AC_2",
        "P_AC_3",
        "Q_AC_1",
        "Q_AC_2",
        "Q_AC_3",
        "S_AC_1",
        "S_AC_2",
        "S_AC_3",
    ) and not any(ph in low for ph in PER_PHASE_TERMS):
        return ""
    if learned in ("I_AC", "I_AC_1", "I_AC_2", "I_AC_3") and is_non_ac_current_name(low):
        return ""
    if learned in (
        "U_AC",
        "U_AC_1",
        "U_AC_2",
        "U_AC_3",
        "U_AC_L1L2",
        "U_AC_L2L3",
        "U_AC_L3L1",
    ) and is_non_ac_voltage_name(low):
        return ""
    if learned in (
        "P_AC",
        "P_AC_1",
        "P_AC_2",
        "P_AC_3",
        "Q_AC",
        "Q_AC_1",
        "Q_AC_2",
        "Q_AC_3",
    ) and is_non_power_measurement_name(low):
        return ""
    if learned in ("FREQ", "FREQ_1", "FREQ_2", "FREQ_3") and is_non_freq_measurement_name(low):
        return ""
    if learned in ("TEMP", "T_AMB") and any(
        k in low
        for k in (
            "internal",
            "interne",
            "cabinet",
            "inverter",
            "heatsink",
            "ambient",
            "ambiante",
            "cell",
            "module",
        )
    ):
        return ""
    if learned in ("MODEL", "SERIAL") and any(
        w in low
        for w in (
            "transformer",
            "ratio",
            "calibration",
            "offset",
            "fault",
            "alarm",
            "register",
            "phase",
            "voltage",
            "current",
            "power",
            "energy",
        )
    ):
        return ""
    if learned in ("U_DC", "I_DC", "P_DC") and re.search(
        r"\b(?:dc_?\d+|mppt\s*\d+|string\s*\d+|pv\s*\d+|entree\s+(?:\S+\s+){0,4}dc)\b",
        low,
    ):
        return ""
    if learned in ("WIND_SPEED", "WIND_BEARING") and (
        "vente" in low or not re.search(r"\b(?:wind|vent|viento|vento|fengsu|fengxiang)\b", low)
    ):
        return ""
    if learned == "RAIN" and not re.search(
        r"\b(?:rain(?:fall)?|pluie|lluvia|pioggia|niederschlag|jiangyuliang)\b", low
    ):
        return ""
    if learned == "E_TOT" and "kwh" not in low and "mwh" not in low and "wh" not in low:
        if any(w in low for w in ("puissance", "power", "potencia", "potenza")) or re.search(
            r"\b(?:kw|mw|w)\b", low
        ):
            return ""
    if (
        learned == "GHI"
        and not re.search(r"\bghi\b", low)
        and not any(
            ctx in low
            for ctx in (
                "solar",
                "irradiance",
                "irradiancia",
                "irraggiamento",
                "pyranometer",
                "radiation",
                "ensoleillement",
                "rayonn",
                "globalstrahlung",
            )
        )
    ):
        return ""
    if learned == "CMD_COMMIT" and re.search(r"\b(?:git|hash|sha\d*|timestamp)\b", low):
        return ""
    if re.match(r"^[IUP]_DC_\d+$", learned) and re.search(r"\b(?:pv|string)\s*\d+", low):
        return ""
    if not is_canonical_sunpm_tag(learned):
        norm = normalize_tag_to_sunpm(learned)
        if norm and is_canonical_sunpm_tag(norm):
            return norm
        if knowledge is None or knowledge is active_kb:
            return ""
    return learned


def infer_sunpm_tag_explained(
    variable_name: str | None,
    existing_tag: str | None = "",
    equipment_type: str | None = "Inverter",
    normalize_existing: bool = True,
    use_learned_dataset: bool = True,
    knowledge: DatasetKnowledge | None = None,
    *,
    unit: str | None = "",
    dtype: str | None = "",
    fc: str | int | None = "",
    action: str | int | None = "",
    get_active_knowledge_fn: Callable[[], DatasetKnowledge | None] | None = None,
) -> TagAttribution:
    """Infer the canonical Webdyn SunPM tag with confidence, evidence, and metrology gating."""
    if isinstance(fc, bool) or isinstance(action, bool):
        bad_field = "fc" if isinstance(fc, bool) else "action"
        return TagAttribution(
            tag="",
            confidence=0.0,
            evidence=f"Rejected non-coercible boolean {bad_field} argument",
            source_rule="metrology:invalid_bool_fc_action",
        )

    var_str = variable_name if isinstance(variable_name, str) else ""
    existing_str = existing_tag if isinstance(existing_tag, str) else ""
    eq_str = equipment_type if isinstance(equipment_type, str) else "Inverter"
    unit_str = unit if isinstance(unit, str) else ""
    dtype_str = dtype if isinstance(dtype, str) else ""
    fc_val: str | int = "" if fc is None else fc
    action_str = "" if action is None else str(action)

    if existing_str:
        resolved = normalize_tag_to_sunpm(existing_str) if normalize_existing else existing_str
        if not resolved:
            resolved = existing_str
        met = validate_tag_metrology(
            resolved,
            unit=unit_str,
            dtype=dtype_str,
            fc=fc_val,
            action=action_str,
            name=var_str,
        )
        if not met.is_valid:
            return TagAttribution(
                tag="",
                confidence=0.0,
                evidence=f"Metrology rejected tag '{resolved}': {met.message}",
                source_rule=f"metrology:{met.code.lower()}",
            )
        return TagAttribution(
            tag=resolved,
            confidence=1.0,
            evidence=f"Preserved/normalized existing tag '{existing_str}' -> '{resolved}'",
            source_rule="existing_tag:normalized"
            if resolved != existing_str
            else "existing_tag:direct",
        )

    clean_n = normalize_multilingual_text(var_str)
    if (
        not clean_n
        or clean_n
        in (
            "reserved",
            "reserve",
            "not used",
            "notused",
            "unused",
            "nu",
            "n.u.",
            "none",
            "-",
            "--",
        )
        or clean_n.startswith(("reserved_", "reserve_"))
        or SCALE_FACTOR_RE.search(clean_n)
    ):
        return TagAttribution(
            tag="",
            confidence=0.0,
            evidence="Ignored reserved, unused, empty, or scale-factor register label",
            source_rule="guard:reserved_or_sf",
        )

    if use_learned_dataset:
        active_kb: DatasetKnowledge | None = None
        if get_active_knowledge_fn is None and knowledge is None:
            from DefFileGenerator.semantics.trainer import get_active_knowledge as _default_get_kb

            active_kb = _default_get_kb()
        elif get_active_knowledge_fn is not None:
            active_kb = get_active_knowledge_fn()
        kb = knowledge if knowledge is not None else active_kb
        if kb:
            learned = kb.get_learned_tag(var_str)
            if learned:
                filtered = _filter_learned_tag(learned, var_str, knowledge, active_kb)
                if filtered:
                    met = validate_tag_metrology(
                        filtered,
                        unit=unit_str,
                        dtype=dtype_str,
                        fc=fc_val,
                        action=action_str,
                        name=var_str,
                    )
                    if met.is_valid:
                        key_tok = clean_variable_key(var_str)
                        return TagAttribution(
                            tag=filtered,
                            confidence=0.86,
                            evidence=f"Matched learned dataset key '{key_tok}' -> '{filtered}'",
                            source_rule="knowledge_base:dataset_knowledge",
                        )

    clean_name = clean_variable_label(var_str)
    low = normalize_multilingual_text(clean_name)

    pack_results = (
        match_command(clean_name, low, eq_str, unit=unit_str),
        match_evse(low, eq_str),
        match_hvac_thermal(low, eq_str),
        match_drives_io(low, eq_str),
        match_pv_inverter(low, eq_str),
        match_bess_bms(low, eq_str),
        match_meters_pq(low, eq_str),
        match_weather_sensors(low, eq_str),
        match_identity_and_status(low, eq_str),
    )

    for candidate in pack_results:
        if candidate is None:
            continue
        if not candidate.tag:
            return candidate
        met = validate_tag_metrology(
            candidate.tag,
            unit=unit_str,
            dtype=dtype_str,
            fc=fc_val,
            action=action_str,
            name=var_str,
        )
        if not met.is_valid:
            return TagAttribution(
                tag="",
                confidence=0.0,
                evidence=f"Metrology rejected candidate '{candidate.tag}': {met.message}",
                source_rule=f"metrology:{met.code.lower()}",
            )
        return candidate

    return TagAttribution(
        tag="",
        confidence=0.0,
        evidence=f"No canonical SunPM rule matched '{clean_name}'",
        source_rule="unmatched",
    )


def infer_sunpm_tag(
    variable_name: str | None,
    existing_tag: str | None = "",
    equipment_type: str | None = "Inverter",
    normalize_existing: bool = True,
    use_learned_dataset: bool = True,
    knowledge: DatasetKnowledge | None = None,
    *,
    unit: str | None = "",
    dtype: str | None = "",
    fc: str | int | None = "",
    action: str | int | None = "",
    get_active_knowledge_fn: Callable[[], DatasetKnowledge | None] | None = None,
) -> str:
    """Infer the official canonical Webdyn SunPM tag for a Modbus variable."""
    return infer_sunpm_tag_explained(
        variable_name=variable_name,
        existing_tag=existing_tag,
        equipment_type=equipment_type,
        normalize_existing=normalize_existing,
        use_learned_dataset=use_learned_dataset,
        knowledge=knowledge,
        unit=unit,
        dtype=dtype,
        fc=fc,
        action=action,
        get_active_knowledge_fn=get_active_knowledge_fn,
    ).tag


__all__ = [
    "TagAttribution",
    "_filter_learned_tag",
    "infer_action_code",
    "infer_sunpm_tag",
    "infer_sunpm_tag_explained",
    "parse_function_code_from_text",
]
