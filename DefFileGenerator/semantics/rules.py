"""Domain-grouped semantic rule engine for SunPM tags, actions, and Modbus function codes."""

from __future__ import annotations

import re
from collections.abc import Callable

from .tags import DatasetKnowledge, is_canonical_sunpm_tag, normalize_tag_to_sunpm

_TEMPORAL_CURRENT_RE = re.compile(
    r"\bcurrent\s+(?:day|month|year|total|active|reactive|apparent|power|energy|demand|"
    r"state|status|fault|alarm|time|date|version|value|mode|tariff|period|yield|generation)\b"
)
_SCALE_FACTOR_RE = re.compile(r"(?:^sf_|_sf$|\bscale\s*factor\b)")
_NON_AC_CURRENT_TERMS: tuple[str, ...] = (
    "dc",
    "mppt",
    "string",
    "bus",
    "leakage",
    "leak",
    "reactive",
    "pv",
    "solar",
    "battery",
    "bat",
    "gleichstrom",
    "zhiliu",
    "continu",
    "volt amps",
    "volt-amps",
    "harmonic",
    "thd",
    "energy",
    "kwh",
    "mwh",
    "power",
    "demand",
    "unbalance",
    "percent",
    "%",
)
_NON_AC_VOLTAGE_TERMS: tuple[str, ...] = ("thd", "harmonic", "unbalance", "setting")
_NON_POWER_MEASUREMENT_TERMS: tuple[str, ...] = (
    "%",
    "percent",
    "pct",
    "regulation",
    "reference",
    "adjust",
    "management",
    "derating",
    "limit",
    "setpoint",
    "setting",
    "ratio",
    "demand",
    "energy",
    "kwh",
    "mwh",
    "kvarh",
    "varh",
    "tariff",
    "temp",
    "temperature",
)
_NON_FREQ_MEASUREMENT_TERMS: tuple[str, ...] = (
    "control",
    "flag",
    "running",
    "adjustment",
    "adjust",
    "regulation",
    "dead zone",
    "deadband",
    "coefficient",
    "droop",
    "setting",
    "limit",
    "protection",
    "trip",
    "fault",
    "alarm",
    "ratio",
    "percent",
    "%",
    "algorithm",
    "segment",
    "exit signal",
)
_PHASE_TO_PHASE_TERMS: tuple[str, ...] = (
    "l1-l2",
    "l2-l3",
    "l3-l1",
    "l1l2",
    "l2l3",
    "l3l1",
    "l1_l2",
    "l2_l3",
    "l3_l1",
    "l1-l3",
    "l1l3",
    "l1 / l2",
    "l2 / l3",
    "l3 / l1",
    " uab",
    " ubc",
    " uca",
    " vab",
    " vbc",
    " vca",
    "(uab)",
    "(ubc)",
    "(uca)",
    "[uab]",
    "[ubc]",
    "[uca]",
    "phase a to phase b",
    "phase b to phase c",
    "phase c to phase a",
    "phase-phase",
    "phase to phase",
    "line-line",
    "line to line",
    "entre phases",
    "entre phase",
    "l1 et l2",
    "l2 et l3",
    "l3 et l1",
    "l2 contre l3",
    "l3 contre l1",
    "l1 contre l2",
    "composée",
    "composee",
)
_PER_PHASE_TERMS: tuple[str, ...] = (
    "phase a",
    "phase b",
    "phase c",
    "phase 1",
    "phase 2",
    "phase 3",
    "phasea",
    "phaseb",
    "phasec",
    "pac1",
    "pac2",
    "pac3",
    "qac1",
    "qac2",
    "qac3",
    "sac1",
    "sac2",
    "sac3",
    "line a",
    "line b",
    "line c",
    "line 1",
    "line 2",
    "line 3",
    " l1",
    " l2",
    " l3",
    "(l1)",
    "(l2)",
    "(l3)",
    "[l1]",
    "[l2]",
    "[l3]",
)


def _clean_variable_label(name: str) -> str:
    clean = name.strip()
    if " - " in clean:
        clean = clean.split(" - ", 1)[1].strip()
    return clean


def _is_non_ac_current_name(low: str) -> bool:
    if any(k in low for k in _NON_AC_CURRENT_TERMS) or bool(re.search(r"\bwh\b", low)):
        return True
    if (
        "current" in low
        and not any(k in low for k in ("courant", "iac", "i_ac", "strom", "dianliu"))
        and _TEMPORAL_CURRENT_RE.search(low)
    ):
        return True
    return False


def _is_non_ac_voltage_name(low: str) -> bool:
    return any(k in low for k in _NON_AC_VOLTAGE_TERMS)


def _is_non_power_measurement_name(low: str) -> bool:
    return any(k in low for k in _NON_POWER_MEASUREMENT_TERMS) or bool(re.search(r"\bwh\b", low))


def _is_non_freq_measurement_name(low: str) -> bool:
    return any(k in low for k in _NON_FREQ_MEASUREMENT_TERMS)


def _filter_learned_tag(
    learned: str,
    variable_name: str,
    knowledge: DatasetKnowledge | None,
    active_kb: DatasetKnowledge | None,
) -> str:
    low = variable_name.lower()
    if learned == "CMD_P_ENA" and "wmaxlim" in low and "ena" not in low:
        return ""
    if learned in ("CMD_P_AC_SET_PERCENT", "CMD_Q_AC_SET_PERCENT") and any(
        u in low for u in ("kw", " w", "[w]", "(w)", "kvar", "var", "abs")
    ):
        return ""
    if learned in ("CMD_P_AC_SET_ABS", "CMD_Q_AC_SET_ABS") and any(
        u in low for u in ("%", "pct", "percent", "pourcent", "percentage")
    ):
        return ""
    if learned in ("U_AC_1", "U_AC_2", "U_AC_3", "U_AC") and any(
        k in low for k in _PHASE_TO_PHASE_TERMS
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
                "setting",
                "limitation",
                "limit",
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
                "retombée",
                "declenchement",
                "déclenchement",
                "nominal",
                "sensibilite",
                "sensibilité",
            )
        ):
            return ""
        if any(ph in low for ph in _PER_PHASE_TERMS):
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
    ) and not any(ph in low for ph in _PER_PHASE_TERMS):
        return ""
    if learned in ("I_AC", "I_AC_1", "I_AC_2", "I_AC_3") and _is_non_ac_current_name(low):
        return ""
    if learned in (
        "U_AC",
        "U_AC_1",
        "U_AC_2",
        "U_AC_3",
        "U_AC_L1L2",
        "U_AC_L2L3",
        "U_AC_L3L1",
    ) and _is_non_ac_voltage_name(low):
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
    ) and _is_non_power_measurement_name(low):
        return ""
    if learned in ("FREQ", "FREQ_1", "FREQ_2", "FREQ_3") and _is_non_freq_measurement_name(low):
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
        r"\b(?:dc_?\d+|mppt\s*\d+|string\s*\d+|pv\s*\d+|entr[e\u00e9]e\s+(?:\S+\s+){0,4}dc)\b",
        low,
    ):
        return ""
    if learned in ("WIND_SPEED", "WIND_BEARING") and (
        "vente" in low or not re.search(r"\b(?:wind|vent)\b", low)
    ):
        return ""
    if learned == "E_TOT" and "kwh" not in low and "mwh" not in low and "wh" not in low:
        if any(w in low for w in ("puissance", "power")) or re.search(r"\b(?:kw|mw|w)\b", low):
            return ""
    if (
        learned == "GHI"
        and not re.search(r"\bghi\b", low)
        and not any(
            ctx in low
            for ctx in (
                "solar",
                "irradiance",
                "pyranometer",
                "radiation",
                "ensoleillement",
                "rayonn",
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


def _infer_command_tag(clean_name: str, n_lower: str) -> str:
    if any(
        k in n_lower
        for k in (
            "start inverter",
            "turn on",
            "démarrage onduleur",
            "demarrage onduleur",
            "einschalten",
            "wechselrichter starten",
            "kaiji",
        )
    ) or (
        re.search(r"\bpower\s+on\b", n_lower)
        and not any(
            p in n_lower
            for p in (
                "active power",
                "reactive power",
                "puissance",
                "power on all",
                "power on phase",
                "power on line",
                "power on conductor",
                "power on grid",
                "power on l1",
                "power on l2",
                "power on l3",
            )
        )
    ):
        return "CMD_ON"
    if any(
        k in n_lower
        for k in (
            "stop inverter",
            "turn off",
            "power off",
            "arrêt onduleur",
            "arret onduleur",
            "ausschalten",
            "wechselrichter stoppen",
            "tingji",
            "guanji",
        )
    ):
        return "CMD_OFF"
    if (
        "power limitation enable" in n_lower
        or "power limit enable" in n_lower
        or ("wmaxlim" in n_lower and "ena" in n_lower)
        or "ctrlpwr_ena" in n_lower
    ):
        return "CMD_P_ENA"
    if "wmaxlimpct" in n_lower and not any(
        suffix in n_lower for suffix in ("ena", "win", "rmp", "rvrt", "sf")
    ):
        return "CMD_P_AC_SET_PERCENT"
    if "reactive power enable" in n_lower or "varpct_ena" in n_lower:
        return "CMD_Q_ENA"
    if (
        "reactive power setpoint" in n_lower
        or "consigne réactif" in n_lower
        or "cmdqpct" in n_lower
        or "cmdangle" in n_lower
    ):
        if "%" in clean_name or "percent" in n_lower or "pct" in n_lower:
            return "CMD_Q_AC_SET_PERCENT"
        if any(k in n_lower for k in ("kvar", "var", "abs")):
            return "CMD_Q_AC_SET_ABS"
        return "CMD_Q_AC_SET_PERCENT"
    if any(
        k in n_lower for k in ("power limit", "power limitation", "cmdpwr", "set active power")
    ) or re.search(r"\b(?:ac\s+)?active\s+power\s+(?:limitation|setpoint|limit|ratio)\b", n_lower):
        if "%" in clean_name or "percent" in n_lower or "pct" in n_lower or "ratio" in n_lower:
            return "CMD_P_AC_SET_PERCENT"
        if re.search(r"\b(?:kw|mw|w|abs)\b", n_lower):
            return "CMD_P_AC_SET_ABS"
        return "CMD_P_AC_SET_PERCENT"
    if "ramp time" in n_lower or "temps de rampe" in n_lower:
        return "CMD_RAMP_TIME_S"
    if "revert time" in n_lower or "timeout period" in n_lower:
        return "CMD_REVERT_TIME_S"
    if (
        "power factor setpoint" in n_lower
        or "consigne facteur de puissance" in n_lower
        or "cmdpf" in n_lower
    ):
        return "CMD_PF"
    if "commit" in n_lower and not re.search(r"\b(?:git|hash|sha\d*|timestamp)\b", n_lower):
        return "CMD_COMMIT"
    return ""


def _infer_ac_voltage_tag(n_lower: str) -> str:
    if not (
        (
            any(k in n_lower for k in ("voltage", "tension", "u_", "v_", "spannung", "dianya"))
            or bool(re.search(r"\b(?:vac|uac|uab|ubc|uca|vab|vbc|vca)\b", n_lower))
        )
        and not any(
            k in n_lower
            for k in (
                "dc",
                "mppt",
                "string",
                "bus",
                "intermediaire",
                "intermédiaire",
                "zwischenkreis",
                "zhiliu",
                "gleichspannung",
            )
        )
        and not _is_non_ac_voltage_name(n_lower)
    ):
        return ""
    if any(
        p in n_lower
        for p in (
            "l1-l2",
            "l1l2",
            "phase a to b",
            "phase a-b",
            "phase a to phase b",
            "uab",
            "vab",
            "l1 et l2",
            "l1 à l2",
            "l1 a l2",
            "l1/l2",
            "l1 contre l2",
            "phase l1 et l2",
            "l1 zu l2",
            "l1 und l2",
            "ab dianya",
            "ab xian dianya",
        )
    ) or re.search(
        r"\b(?:l1\s*(?:et|-|_|/|a|à|contre|zu|und|to)\s*l2|(?:phase|line)\s*[1a]\s*(?:et|-|_|/|a|à|contre|to|zu|und)\s*(?:(?:phase|line)\s*)?[2b])\b",
        n_lower,
    ):
        return "U_AC_L1L2"
    if any(
        p in n_lower
        for p in (
            "l2-l3",
            "l2l3",
            "phase b to c",
            "phase b-c",
            "phase b to phase c",
            "ubc",
            "vbc",
            "l2 et l3",
            "l2 à l3",
            "l2 a l3",
            "l2/l3",
            "l2 contre l3",
            "phase l2 et l3",
            "l2 zu l3",
            "l2 und l3",
            "bc dianya",
            "bc xian dianya",
        )
    ) or re.search(
        r"\b(?:l2\s*(?:et|-|_|/|a|à|contre|zu|und|to)\s*l3|(?:phase|line)\s*[2b]\s*(?:et|-|_|/|a|à|contre|to|zu|und)\s*(?:(?:phase|line)\s*)?[3c])\b",
        n_lower,
    ):
        return "U_AC_L2L3"
    if any(
        p in n_lower
        for p in (
            "l3-l1",
            "l3l1",
            "phase c to a",
            "phase c-a",
            "phase c to phase a",
            "uca",
            "vca",
            "l3 et l1",
            "l3 à l1",
            "l3 a l1",
            "l3/l1",
            "l3 contre l1",
            "phase l3 et l1",
            "l3 zu l1",
            "l3 und l1",
            "ca dianya",
            "ca xian dianya",
        )
    ) or re.search(
        r"\b(?:l3\s*(?:et|-|_|/|a|à|contre|zu|und|to)\s*l1|(?:phase|line)\s*[3c]\s*(?:et|-|_|/|a|à|contre|to|zu|und)\s*(?:(?:phase|line)\s*)?[1a])\b",
        n_lower,
    ):
        return "U_AC_L3L1"
    if re.search(
        r"\b(?:l1-n|l1_n|phase\s*[a1]|line\s*[a1]|a\s*xiang)\b|\b(?:l1|ua)\b|\bl1_\d+\b",
        n_lower,
    ):
        return "U_AC_1"
    if re.search(
        r"\b(?:l2-n|l2_n|phase\s*[b2]|line\s*[b2]|b\s*xiang)\b|\b(?:l2|ub)\b|\bl2_\d+\b",
        n_lower,
    ):
        return "U_AC_2"
    if re.search(
        r"\b(?:l3-n|l3_n|phase\s*[c3]|line\s*[c3]|c\s*xiang)\b|\b(?:l3|uc)\b|\bl3_\d+\b",
        n_lower,
    ):
        return "U_AC_3"
    if re.search(
        r"\b(?:grid\s+voltage|tension\s+r[eé]seau|netzspannung|wangce\s*dianya|dianwang\s*dianya|ac\s+voltage|vac|uac)\b",
        n_lower,
    ):
        return "U_AC_L1L2"
    return ""


def _infer_ac_current_tag(n_lower: str) -> str:
    if not (
        any(k in n_lower for k in ("current", "courant", "i_ac", "iac", "strom", "dianliu"))
        and not _is_non_ac_current_name(n_lower)
    ):
        return ""
    if re.search(
        r"\b(?:phase\s*[a1]|line\s*[a1]|a\s*xiang)\b|\b(?:l1|ia|iac1)\b|\bl1_\d+\b", n_lower
    ):
        return "I_AC_1"
    if re.search(
        r"\b(?:phase\s*[b2]|line\s*[b2]|b\s*xiang)\b|\b(?:l2|ib|iac2)\b|\bl2_\d+\b", n_lower
    ):
        return "I_AC_2"
    if re.search(
        r"\b(?:phase\s*[c3]|line\s*[c3]|c\s*xiang)\b|\b(?:l3|ic|iac3)\b|\bl3_\d+\b", n_lower
    ):
        return "I_AC_3"
    if (
        re.search(
            r"\b(?:total|sum|ac\s+current|courant\s+ac\s+total|line\s+current|iac|i_ac|rmsac|is|courant\s+(?:du\s+)?r[eé]seau|netzstrom|zong\s*dianliu|wangce\s*dianliu)\b",
            n_lower,
        )
        or "linecurrent" in n_lower
        or n_lower.strip()
        in ("courant", "courant ac", "current", "grid current", "strom", "netzstrom", "dianliu")
    ):
        return "I_AC"
    return ""


def _infer_power_freq_pf_tag(n_lower: str, equipment_type: str) -> str:
    if any(
        k in n_lower
        for k in (
            "reactive power",
            "puissance réactive",
            "puissance reactive",
            "reactivepower",
            "qac",
            "blindleistung",
            "wugong",
        )
    ) and not _is_non_power_measurement_name(n_lower):
        if re.search(
            r"\b(?:phase\s*[a1]|line\s*[a1]|a\s*xiang)\b|\b(?:l1|qac1|reactivepow1)\b", n_lower
        ):
            return "Q_AC_1"
        if re.search(
            r"\b(?:phase\s*[b2]|line\s*[b2]|b\s*xiang)\b|\b(?:l2|qac2|reactivepow2)\b", n_lower
        ):
            return "Q_AC_2"
        if re.search(
            r"\b(?:phase\s*[c3]|line\s*[c3]|c\s*xiang)\b|\b(?:l3|qac3|reactivepow3)\b", n_lower
        ):
            return "Q_AC_3"
        return "Q_AC"

    if (
        re.search(
            r"\b(?:nominal|rated|nenn)\s+(?:active\s+)?power\b|\bnennleistung\b|\beding\s*gonglv\b",
            n_lower,
        )
        or re.search(
            r"\bpuissance\s+(?:active\s+)?(?:assignee|assignée|nominale)\b|\b(?:wmaxoutrtg|plimit)\b|\bmaximum\s+(?:possible\s+)?(?:continuous\s+|permanent\s+)?active\s+power\b",
            n_lower,
        )
        or n_lower.strip()
        in (
            "nominal power",
            "rated power",
            "p_rated",
            "prated",
            "nennleistung",
            "eding gonglv",
            "puissance nominale",
        )
    ):
        return "P_RATED"

    is_active_power = not _is_non_power_measurement_name(n_lower) and (
        bool(
            re.search(
                r"\b(?:(?:ac|output)\s+)?active\s+power\b|\bpuissance\s+active\b|\breal\s*power\b|\bpac\b|\bactivepow|\bp_total\b|\btotal_power\b|\bwirkleistung\b|\b(?<!zhengxiang\s)(?<!fanxiang\s)yougong(?:\s*gonglv|\s*l[123])?\b|\bpuissance\s*(?:l[123]|phase\s*[123abc])\b",
                n_lower,
            )
        )
        or (
            any(k in n_lower for k in ("power", "puissance", "leistung", "gonglv"))
            and any(m in n_lower for m in ("active", "wirk", "import", "export", "yougong"))
            and not any(
                r in n_lower
                for r in (
                    "reactive",
                    "réactive",
                    "apparent",
                    "apparente",
                    "blind",
                    "schein",
                    "wugong",
                    "shizai",
                )
            )
        )
        or (
            equipment_type == "Inverter"
            and n_lower.strip()
            in (
                "power",
                "active power",
                "output power",
                "puissance",
                "puissance ac",
                "wirkleistung",
                "yougong",
                "yougong gonglv",
            )
        )
    )
    if is_active_power:
        if re.search(
            r"\b(?:phase\s*[a1]|line\s*[a1]|a\s*xiang)\b|\b(?:l1|pac1|activepow1)\b|\bl1_\d+\b",
            n_lower,
        ):
            return "P_AC_1"
        if re.search(
            r"\b(?:phase\s*[b2]|line\s*[b2]|b\s*xiang)\b|\b(?:l2|pac2|activepow2)\b|\bl2_\d+\b",
            n_lower,
        ):
            return "P_AC_2"
        if re.search(
            r"\b(?:phase\s*[c3]|line\s*[c3]|c\s*xiang)\b|\b(?:l3|pac3|activepow3)\b|\bl3_\d+\b",
            n_lower,
        ):
            return "P_AC_3"
        return "P_AC"

    if any(
        k in n_lower
        for k in (
            "apparent power",
            "puissance apparente",
            "scheinleistung",
            "shizai gonglv",
            "shizai",
        )
    ) or re.search(r"\b(?:sac|s_ac)\b", n_lower):
        if re.search(r"\b(?:phase\s*[a1]|l1\b|sac1\b|a\s*xiang)", n_lower):
            return "S_AC_1"
        if re.search(r"\b(?:phase\s*[b2]|l2\b|sac2\b|b\s*xiang)", n_lower):
            return "S_AC_2"
        if re.search(r"\b(?:phase\s*[c3]|l3\b|sac3\b|c\s*xiang)", n_lower):
            return "S_AC_3"
        return "S_AC"

    if (
        any(
            k in n_lower
            for k in (
                "frequency",
                "fréquence",
                "frequence",
                "gridfrequency",
                "frequenz",
                "netzfrequenz",
                "pinlv",
            )
        )
        or re.search(r"\bfac\b", n_lower)
    ) and not _is_non_freq_measurement_name(n_lower):
        if re.search(r"\b(?:phase\s*[a1]|l1\b|a\s*xiang)", n_lower):
            return "FREQ_1"
        if re.search(r"\b(?:phase\s*[b2]|l2\b|b\s*xiang)", n_lower):
            return "FREQ_2"
        if re.search(r"\b(?:phase\s*[c3]|l3\b|c\s*xiang)", n_lower):
            return "FREQ_3"
        return "FREQ"

    if any(
        k in n_lower
        for k in (
            "power factor",
            "facteur de puissance",
            "cosphi",
            "cos_phi",
            "cos phi",
            "cosφ",
            "powerfactor",
            "facteur de decalage",
            "facteur de décalage",
            "facteur de dephasage",
            "facteur de déphasage",
            "verschiebungsfaktor",
            "leistungsfaktor",
            "gonglv yinshu",
            "gonglvyinshu",
        )
    ) and not any(
        ex in n_lower
        for ex in (
            "type",
            "excitation",
            "mode",
            "consigne",
            "setpoint",
            "timeout",
            "filtre",
            "taux",
            "retombee",
            "retombée",
            "declenchement",
            "déclenchement",
            "nominal",
            "sensibilite",
            "sensibilité",
        )
    ):
        if re.search(r"\b(?:phase\s*[a1]|l1\b|a\s*xiang)", n_lower):
            return "PF_1"
        if re.search(r"\b(?:phase\s*[b2]|l2\b|b\s*xiang)", n_lower):
            return "PF_2"
        if re.search(r"\b(?:phase\s*[c3]|l3\b|c\s*xiang)", n_lower):
            return "PF_3"
        return "PF"

    return ""


def _infer_energy_tag(n_lower: str) -> str:
    is_power_metric = any(
        p in n_lower for p in ("power", "puissance", "leistung", "gonglv")
    ) and not any(u in n_lower for u in ("kwh", "mwh", "wh"))
    is_energy = not is_power_metric and (
        any(
            k in n_lower
            for k in (
                "energy",
                "énergie",
                "energie",
                "yield",
                "ertrag",
                "fadianliang",
                "generation",
            )
        )
        or any(
            k in n_lower
            for k in (
                "active import",
                "active export",
                "import active",
                "export active",
                "forward active",
                "reverse active",
            )
        )
        or any(
            k in n_lower
            for k in (
                "wirkenergie",
                "bezugsenergie",
                "einspeiseenergie",
                "bezug",
                "einspeisung",
            )
        )
        or any(
            k in n_lower
            for k in (
                "zhengxiang yougong",
                "fanxiang yougong",
                "maidian dianliang",
                "zong fadianliang",
                "rifadianliang",
                "prélèvement",
                "prelevement",
            )
        )
        or (
            any(k in n_lower for k in ("import", "export", "feed-in", "feedin", "injection"))
            and any(
                u in n_lower
                for u in (
                    "kwh",
                    "mwh",
                    "wh",
                    "index",
                    "compteur",
                    "meter",
                    "active",
                    "actif",
                    "injectée",
                    "injectee",
                    "total",
                    "day",
                    "daily",
                )
            )
        )
    )
    if not is_energy:
        return ""
    if any(
        k in n_lower
        for k in (
            "daily",
            "today",
            "jour",
            "energyday",
            "tagesertrag",
            "tagesenergie",
            "heute",
            "rifadianliang",
            "dangri fadianliang",
            "jinri fadianliang",
        )
    ):
        return "E_DAY"
    if any(
        k in n_lower
        for k in (
            "export",
            "exportée",
            "exportee",
            "reverse",
            "inverse",
            "negative",
            "négative",
            "inject",
            "feed-in",
            "feedin",
            "surplus",
            "einspeisung",
            "einspeiseenergie",
            "fanxiang yougong",
            "fanxiang dianliang",
        )
    ):
        if not any(
            ph in n_lower
            for ph in (
                "phase a",
                "phase b",
                "phase c",
                "phase 1",
                "phase 2",
                "phase 3",
                "phase_a",
                "phase_b",
                "phase_c",
                "phase_1",
                "phase_2",
                "phase_3",
                "net",
            )
        ) and not re.search(r"\b(?:l1|l2|l3)\b", n_lower):
            return "E_EXP"
    if (
        any(
            k in n_lower
            for k in (
                "import",
                "importée",
                "importee",
                "prélèvement",
                "prelevement",
                "soutirage",
                "bezug",
                "bezugsenergie",
                "zhengxiang yougong",
                "zhengxiang dianliang",
                "conso",
            )
        )
        and "autoconso" not in n_lower
    ):
        return "E_IMP"
    if any(
        k in n_lower
        for k in (
            "total",
            "cumulative",
            "lifetime",
            "life",
            "energytotal",
            "gesamtertrag",
            "gesamtenergie",
            "leiji fadianliang",
            "zong fadianliang",
            "fadianliang",
            "ertrag",
            "wirkenergie",
        )
    ):
        if re.search(r"\b(?:phase\s*[a1]|l1\b)", n_lower):
            return "E_TOT_1"
        if re.search(r"\b(?:phase\s*[b2]|l2\b)", n_lower):
            return "E_TOT_2"
        if re.search(r"\b(?:phase\s*[c3]|l3\b)", n_lower):
            return "E_TOT_3"
        return "E_TOT"
    return ""


def _infer_dc_and_temp_tag(n_lower: str, eq_lower: str) -> str:
    if any(
        k in n_lower
        for k in ("rated power", "nominal power", "puissance nominale", "plant capacity")
    ):
        return "P_RATED"

    m_dc_inp = (
        re.search(r"\bmppt\s*(\d+)", n_lower)
        or re.search(r"\b(?:entree|entrée)\s*(?:courant|tension|puissance)?\s*dc_?(\d+)", n_lower)
        or re.search(r"\bdc\s*(?:input|entrée|entree)\s*(\d+)", n_lower)
        or re.search(r"\bdc_?in_?(\d+)", n_lower)
    )
    if m_dc_inp:
        idx = m_dc_inp.group(1)
        if any(k in n_lower for k in ("current", "courant")) or re.search(r"\bi_", n_lower):
            return f"I_DC_MPPT_{idx}"
        if any(k in n_lower for k in ("voltage", "tension")) or re.search(r"\b[uv]_", n_lower):
            return f"U_DC_MPPT_{idx}"
        if any(k in n_lower for k in ("power", "puissance")) or re.search(r"\bp_", n_lower):
            return f"P_DC_MPPT_{idx}"

    m_str = re.search(r"\b(?:pv|string)\s*(\d+)", n_lower)
    if m_str:
        idx = m_str.group(1)
        if any(k in n_lower for k in ("current", "courant")) or re.search(r"\bi_", n_lower):
            return f"I_DC_STRING_{idx}"
        if any(k in n_lower for k in ("voltage", "tension")) or re.search(r"\b[uv]_", n_lower):
            return f"U_DC_STRING_{idx}"

    if (
        (
            "dc" in n_lower
            and not re.search(
                r"\b(?:dc_?\d+|mppt\s*\d+|string\s*\d+|pv\s*\d+|entr[e\u00e9]e\s+(?:\S+\s+){0,4}dc)\b",
                n_lower,
            )
        )
        or re.search(r"\bbus\b", n_lower) is not None
        or "circuit intermediaire" in n_lower
        or "circuit intermédiaire" in n_lower
        or "zwischenkreis" in n_lower
        or "gleichspannung" in n_lower
        or "gleichstrom" in n_lower
        or "zhiliu" in n_lower
        or re.search(r"\bcourant\s+continu\b", n_lower) is not None
        or re.search(r"\btension\s+continue?\b", n_lower) is not None
    ):
        if any(
            k in n_lower
            for k in ("voltage", "tension", "udc", "vdc", "gleichspannung", "spannung", "dianya")
        ):
            return "U_DC"
        if any(
            k in n_lower for k in ("current", "courant", "idc", "gleichstrom", "strom", "dianliu")
        ):
            return "I_DC"
        if any(k in n_lower for k in ("power", "puissance", "pdc", "leistung", "gonglv")):
            return "P_DC"

    if any(k in n_lower for k in ("temperature", "température", "temp", "temperatur", "wendu")):
        if any(k in n_lower for k in ("ambient", "ambiante", "umgebung", "huanjing")):
            return "TEMP_AMB"
        if any(k in n_lower for k in ("cell", "module", "panel", "modul")):
            return "TEMP_CELL"
        if any(k in n_lower for k in ("battery", "batterie", "dianchi")) or eq_lower in (
            "battery",
            "bess",
        ):
            return "TEMP"
        if any(
            k in n_lower
            for k in (
                "internal",
                "interne",
                "interieure",
                "intérieure",
                "innen",
                "neibu",
                "cabinet",
                "inverter",
                "heatsink",
                "kuehlkoerper",
                "kühlkörper",
                "radiateur",
                "control board",
                "board",
            )
        ):
            return "TEMP_INT"
    return ""


def _infer_sensor_bess_identity_tag(n_lower: str, eq_lower: str) -> str:
    if re.search(r"\bghi\b", n_lower) or (
        "horizontal" in n_lower
        and any(
            ctx in n_lower
            for ctx in (
                "solar",
                "irradiance",
                "pyranometer",
                "radiation",
                "ensoleillement",
                "rayonn",
            )
        )
    ):
        return "GHI"
    if any(
        k in n_lower
        for k in ("poa", "plane of array", "irradiance", "pyranometer", "ensoleillement")
    ):
        return "POA"
    if (
        re.search(r"\b(?:wind|vent|vitesse du vent|wind\s*speed)\b", n_lower)
        and "vente" not in n_lower
    ):
        if any(k in n_lower for k in ("direction", "bearing", "angle")):
            return "WIND_BEARING"
        return "WIND_SPEED"
    if "humidity" in n_lower or "humidité" in n_lower:
        return "HUMIDITY"
    if "pressure" in n_lower or "pression" in n_lower:
        return "PRESSURE"
    if re.search(r"\brain(?:fall)?\b", n_lower) or "pluie" in n_lower:
        return "RAIN"

    if (
        eq_lower in ("battery", "bess")
        or "battery" in n_lower
        or "batterie" in n_lower
        or "dianchi" in n_lower
        or re.search(
            r"\b(?:state\s+of\s+(?:charge|health)|[eé]tat\s+de\s+(?:charge|sant[eé])|ladezustand|alterungszustand|gesundheitszustand|shengyu\s*dianliang|jiankang\s*zhuangtai)\b",
            n_lower,
        )
    ):
        if re.search(
            r"\b(?:state\s+of\s+charge|soc|charge\s+state|[eé]tat\s+de\s+charge|ladezustand|shengyu\s*dianliang|dianchi\s*dianliang)\b",
            n_lower,
        ):
            return "SOC"
        if re.search(
            r"\b(?:state\s+of\s+health|soh|[eé]tat\s+de\s+sant[eé]|sant[eé]|alterungszustand|gesundheitszustand|jiankang\s*zhuangtai)\b",
            n_lower,
        ):
            return "SOH"

    if n_lower.strip() in (
        "etat",
        "état",
        "operating state",
        "inverter state",
        "device status",
        "status",
        "betriebszustand",
        "gerätestatus",
        "geraetestatus",
        "yunxing zhuangtai",
        "zhuangtai",
    ):
        return "STATE"

    if any(k in n_lower for k in ("insulation", "isolement", "r_iso", "isolation")) and not any(
        bad in n_lower for bad in ("fault", "alarm", "error", "warning", "defaut", "défaut")
    ):
        return "R_ISO"

    if any(
        k in n_lower
        for k in ("serial number", "numéro de série", "device_sn", "seriennummer", "xuliehao")
    ) or re.search(r"\b(?:sn|s/n)\b", n_lower):
        return "SERIAL"
    if any(
        k in n_lower
        for k in ("model", "modèle", "product model", "device model", "modell", "xinghao")
    ):
        return "MODEL"
    if any(
        k in n_lower
        for k in (
            "manufacturer",
            "constructeur",
            "fabricant",
            "hersteller",
            "changjia",
            "zhizaoshang",
        )
    ):
        return "MANUFACTURER"
    if any(
        k in n_lower
        for k in (
            "modbus address",
            "slave address",
            "adresse modbus",
            "slave id",
            "geräteadresse",
            "geraeteadresse",
            "shebei dizhi",
        )
    ):
        return "UNIT_ID"

    if eq_lower in ("display", "afficheur") or "display" in n_lower:
        if "avoided" in n_lower or "évité" in n_lower or "co2" in n_lower:
            if any(k in n_lower for k in ("day", "daily", "jour")):
                return "AVOIDED_CO2_DAY"
            return "AVOIDED_CO2"
        if "self-consumption" in n_lower or "autoconso" in n_lower:
            return "SELF_CONSUMPTION_RATIO"
        if "consumption" in n_lower or "conso" in n_lower:
            return "LOAD_P_AC"
    return ""


def infer_sunpm_tag(
    variable_name: str,
    existing_tag: str = "",
    equipment_type: str = "Inverter",
    normalize_existing: bool = True,
    use_learned_dataset: bool = True,
    knowledge: DatasetKnowledge | None = None,
    *,
    get_active_knowledge_fn: Callable[[], DatasetKnowledge | None] | None = None,
) -> str:
    """Infer the official canonical Webdyn SunPM tag for a Modbus variable."""
    if existing_tag:
        if normalize_existing:
            normalized = normalize_tag_to_sunpm(existing_tag)
            if normalized:
                return normalized
        return existing_tag

    clean_n = variable_name.strip().lower()
    if (
        not clean_n
        or clean_n
        in (
            "reserved",
            "réservé",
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
        or _SCALE_FACTOR_RE.search(clean_n)
    ):
        return ""

    if use_learned_dataset:
        active_kb: DatasetKnowledge | None = None
        if get_active_knowledge_fn is None and knowledge is None:
            from DefFileGenerator.semantics.trainer import get_active_knowledge as _default_get_kb

            active_kb = _default_get_kb()
        elif get_active_knowledge_fn is not None:
            active_kb = get_active_knowledge_fn()
        kb = knowledge if knowledge is not None else active_kb
        if kb:
            learned = kb.get_learned_tag(variable_name)
            if learned:
                filtered = _filter_learned_tag(learned, variable_name, knowledge, active_kb)
                if filtered:
                    return filtered

    clean_name = _clean_variable_label(variable_name)
    n_lower = clean_name.lower()
    eq_lower = equipment_type.lower()

    for candidate in (
        _infer_command_tag(clean_name, n_lower),
        _infer_ac_voltage_tag(n_lower),
        _infer_ac_current_tag(n_lower),
        _infer_power_freq_pf_tag(n_lower, equipment_type),
        _infer_energy_tag(n_lower),
        _infer_dc_and_temp_tag(n_lower, eq_lower),
        _infer_sensor_bess_identity_tag(n_lower, eq_lower),
    ):
        if candidate:
            return candidate

    return ""


def infer_action_code(name: str, fc: str | int = 4, rw_field: str = "") -> str:
    """Determine the WebdynSunPM Action code ('0', '1', '9', or '4')."""
    n_lower = name.lower().strip()
    rw_lower = str(rw_field).lower().strip()
    fc_str = str(fc).strip()

    if "reserve" in n_lower or "reserved" in n_lower or n_lower in ("res", "res.", "nc"):
        return "0"

    if (fc_str in ("1", "5", "6", "15", "16") or "w" in rw_lower) and any(
        k in n_lower
        for k in (
            "write",
            "cmd",
            "command",
            "commande",
            "control",
            "contrôle",
            "set",
            "consigne",
            "setting",
            "mode",
            "duration",
            "limit",
            "on/off",
            "enable",
        )
    ):
        return "1"

    if any(
        k in n_lower
        for k in (
            "alarm",
            "alarme",
            "status",
            "fault",
            "failure",
            "fail",
            "error",
            "erreur",
            "alert",
            "alerte",
            "crash-stop",
            "trip",
            "warning",
            "état",
            "defaut",
            "défaut",
            "panne",
            "lost",
            "abnormality",
        )
    ):
        return "9"

    return "4"


def parse_function_code_from_text(text: str) -> str:
    """Extract Modbus Function Code from section banners ('1', '2', '3', or '4')."""
    t_lower = text.lower()
    if re.search(r"\b(?:0x01|0x05|0x0f|fc0?1|fc0?5|fc15|code\s*fonction\s*0?1)\b", t_lower) or (
        "read coil" in t_lower or "write coil" in t_lower
    ):
        return "1"
    if re.search(r"\b(?:0x02|fc0?2|code\s*fonction\s*0?2)\b", t_lower) or "discrete" in t_lower:
        return "2"
    if (
        re.search(r"\b(?:0x04|fc0?4|code\s*fonction\s*0?4)\b", t_lower)
        or "input register" in t_lower
        or "input reg" in t_lower
        or "eingangsregister" in t_lower
        or re.search(r"registres?\s+d['\u2019]entr[e\u00e9]e", t_lower)
    ):
        return "4"
    if any(
        code in t_lower
        for code in (
            "0x03",
            "0x06",
            "0x10",
            "fc03",
            "fc3",
            "fc06",
            "fc6",
            "fc16",
            "holding",
            "halteregister",
            "maintien",
        )
    ):
        return "3"
    if "coil" in t_lower:
        return "1"

    m = re.search(r"(?:function\s*code|code\s*fonction|fc)\s*[:=\s]\s*(0?[1-6]|1[056])\b", t_lower)
    if m:
        val = m.group(1).lstrip("0") or "1"
        if val in ("1", "5", "15"):
            return "1"
        if val == "2":
            return "2"
        if val in ("3", "6", "16", "10"):
            return "3"
        if val == "4":
            return "4"

    return "4"
