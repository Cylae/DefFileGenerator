"""Domain pack: Energy Meters, Power Quality Analyzers, AC Electrical & Energy Totals."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import (
    TagAttribution,
    is_non_ac_current_name,
    is_non_ac_voltage_name,
    is_non_freq_measurement_name,
    is_non_power_measurement_name,
)


def _match_ac_voltage(low: str) -> TagAttribution | None:
    if not (
        (
            any(
                k in low
                for k in (
                    "voltage",
                    "tension",
                    "tensione",
                    "u_",
                    "v_",
                    "spannung",
                    "dianya",
                )
            )
            or bool(re.search(r"\b(?:vac|uac|uab|ubc|uca|vab|vbc|vca)\b", low))
        )
        and not any(
            k in low
            for k in (
                "dc",
                "mppt",
                "string",
                "bus",
                "intermediaire",
                "zwischenkreis",
                "zhiliu",
                "gleichspannung",
                "cell",
                "celda",
                "cella",
                "continua",
            )
        )
        and not is_non_ac_voltage_name(low)
    ):
        return None

    if any(
        p in low
        for p in (
            "l1-l2",
            "l1l2",
            "phase a to b",
            "phase a-b",
            "phase a to phase b",
            "uab",
            "vab",
            "l1 et l2",
            "l1 a l2",
            "l1 y l2",
            "l1 e l2",
            "l1/l2",
            "l1 contre l2",
            "phase l1 et l2",
            "l1 zu l2",
            "l1 und l2",
            "ab dianya",
            "ab xian dianya",
        )
    ) or re.search(
        r"\b(?:l1\s*(?:et|-|_|/|a|y|e|contre|zu|und|to)\s*l2|"
        r"(?:phase|line|fase|linea)\s*[1a]\s*(?:et|-|_|/|a|y|e|contre|to|zu|und)\s*"
        r"(?:(?:phase|line|fase|linea)\s*)?[2b])\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_L1L2",
            confidence=0.95,
            evidence="Matched AC phase-to-phase L1-L2 voltage",
            source_rule="pack:meters_pq:u_ac_l1l2",
        )
    if any(
        p in low
        for p in (
            "l2-l3",
            "l2l3",
            "phase b to c",
            "phase b-c",
            "phase b to phase c",
            "ubc",
            "vbc",
            "l2 et l3",
            "l2 a l3",
            "l2 y l3",
            "l2 e l3",
            "l2/l3",
            "l2 contre l3",
            "phase l2 et l3",
            "l2 zu l3",
            "l2 und l3",
            "bc dianya",
            "bc xian dianya",
        )
    ) or re.search(
        r"\b(?:l2\s*(?:et|-|_|/|a|y|e|contre|zu|und|to)\s*l3|"
        r"(?:phase|line|fase|linea)\s*[2b]\s*(?:et|-|_|/|a|y|e|contre|to|zu|und)\s*"
        r"(?:(?:phase|line|fase|linea)\s*)?[3c])\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_L2L3",
            confidence=0.95,
            evidence="Matched AC phase-to-phase L2-L3 voltage",
            source_rule="pack:meters_pq:u_ac_l2l3",
        )
    if any(
        p in low
        for p in (
            "l3-l1",
            "l3l1",
            "phase c to a",
            "phase c-a",
            "phase c to phase a",
            "uca",
            "vca",
            "l3 et l1",
            "l3 a l1",
            "l3 y l1",
            "l3 e l1",
            "l3/l1",
            "l3 contre l1",
            "phase l3 et l1",
            "l3 zu l1",
            "l3 und l1",
            "ca dianya",
            "ca xian dianya",
        )
    ) or re.search(
        r"\b(?:l3\s*(?:et|-|_|/|a|y|e|contre|zu|und|to)\s*l1|"
        r"(?:phase|line|fase|linea)\s*[3c]\s*(?:et|-|_|/|a|y|e|contre|to|zu|und)\s*"
        r"(?:(?:phase|line|fase|linea)\s*)?[1a])\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_L3L1",
            confidence=0.95,
            evidence="Matched AC phase-to-phase L3-L1 voltage",
            source_rule="pack:meters_pq:u_ac_l3l1",
        )
    if re.search(
        r"\b(?:l1-n|l1_n|phase\s*[a1]|line\s*[a1]|fase\s*[a1]|linea\s*[a1]|a\s*xiang)\b|\b(?:l1|ua)\b|\bl1_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_1",
            confidence=0.94,
            evidence="Matched AC phase 1 / L1 voltage",
            source_rule="pack:meters_pq:u_ac_1",
        )
    if re.search(
        r"\b(?:l2-n|l2_n|phase\s*[b2]|line\s*[b2]|fase\s*[b2]|linea\s*[b2]|b\s*xiang)\b|\b(?:l2|ub)\b|\bl2_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_2",
            confidence=0.94,
            evidence="Matched AC phase 2 / L2 voltage",
            source_rule="pack:meters_pq:u_ac_2",
        )
    if re.search(
        r"\b(?:l3-n|l3_n|phase\s*[c3]|line\s*[c3]|fase\s*[c3]|linea\s*[c3]|c\s*xiang)\b|\b(?:l3|uc)\b|\bl3_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_3",
            confidence=0.94,
            evidence="Matched AC phase 3 / L3 voltage",
            source_rule="pack:meters_pq:u_ac_3",
        )
    if re.search(
        r"\b(?:grid\s+voltage|tension\s+reseau|tension\s+de\s+red|tensione\s+di\s+rete|"
        r"netzspannung|wangce\s*dianya|dianwang\s*dianya|ac\s+voltage|vac|uac)\b",
        low,
    ):
        return TagAttribution(
            tag="U_AC_L1L2",
            confidence=0.88,
            evidence="Matched aggregate/grid AC voltage label",
            source_rule="pack:meters_pq:u_ac_grid",
        )
    return None


def _match_ac_current(low: str) -> TagAttribution | None:
    if not (
        any(
            k in low
            for k in (
                "current",
                "courant",
                "corriente",
                "corrente",
                "i_ac",
                "iac",
                "strom",
                "dianliu",
            )
        )
        and not is_non_ac_current_name(low)
    ):
        return None

    if re.search(
        r"\b(?:phase\s*[a1]|line\s*[a1]|fase\s*[a1]|linea\s*[a1]|a\s*xiang)\b|\b(?:l1|ia|iac1)\b|\bl1_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="I_AC_1",
            confidence=0.94,
            evidence="Matched AC phase 1 / L1 current",
            source_rule="pack:meters_pq:i_ac_1",
        )
    if re.search(
        r"\b(?:phase\s*[b2]|line\s*[b2]|fase\s*[b2]|linea\s*[b2]|b\s*xiang)\b|\b(?:l2|ib|iac2)\b|\bl2_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="I_AC_2",
            confidence=0.94,
            evidence="Matched AC phase 2 / L2 current",
            source_rule="pack:meters_pq:i_ac_2",
        )
    if re.search(
        r"\b(?:phase\s*[c3]|line\s*[c3]|fase\s*[c3]|linea\s*[c3]|c\s*xiang)\b|\b(?:l3|ic|iac3)\b|\bl3_\d+\b",
        low,
    ):
        return TagAttribution(
            tag="I_AC_3",
            confidence=0.94,
            evidence="Matched AC phase 3 / L3 current",
            source_rule="pack:meters_pq:i_ac_3",
        )
    if (
        re.search(
            r"\b(?:total|sum|ac\s+current|courant\s+ac\s+total|corriente\s+ac|corrente\s+ac|"
            r"line\s+current|iac|i_ac|rmsac|is|courant\s+(?:du\s+)?reseau|"
            r"corriente\s+(?:de\s+)?red|corrente\s+(?:di\s+)?rete|netzstrom|"
            r"zong\s*dianliu|wangce\s*dianliu)\b",
            low,
        )
        or "linecurrent" in low
        or low.strip()
        in (
            "courant",
            "courant ac",
            "current",
            "grid current",
            "strom",
            "netzstrom",
            "dianliu",
            "corriente",
            "corrente",
        )
    ):
        return TagAttribution(
            tag="I_AC",
            confidence=0.92,
            evidence="Matched total/line AC current",
            source_rule="pack:meters_pq:i_ac",
        )
    return None


def _match_power_freq_pf(low: str, equipment_type: str) -> TagAttribution | None:
    if any(
        k in low
        for k in (
            "reactive power",
            "puissance reactive",
            "potencia reactiva",
            "potenza reattiva",
            "reactivepower",
            "qac",
            "blindleistung",
            "wugong",
        )
    ) and not is_non_power_measurement_name(low):
        if re.search(
            r"\b(?:phase\s*[a1]|line\s*[a1]|fase\s*[a1]|a\s*xiang)\b|\b(?:l1|qac1|reactivepow1)\b",
            low,
        ):
            return TagAttribution(
                tag="Q_AC_1",
                confidence=0.94,
                evidence="Matched phase 1 reactive power",
                source_rule="pack:meters_pq:q_ac_1",
            )
        if re.search(
            r"\b(?:phase\s*[b2]|line\s*[b2]|fase\s*[b2]|b\s*xiang)\b|\b(?:l2|qac2|reactivepow2)\b",
            low,
        ):
            return TagAttribution(
                tag="Q_AC_2",
                confidence=0.94,
                evidence="Matched phase 2 reactive power",
                source_rule="pack:meters_pq:q_ac_2",
            )
        if re.search(
            r"\b(?:phase\s*[c3]|line\s*[c3]|fase\s*[c3]|c\s*xiang)\b|\b(?:l3|qac3|reactivepow3)\b",
            low,
        ):
            return TagAttribution(
                tag="Q_AC_3",
                confidence=0.94,
                evidence="Matched phase 3 reactive power",
                source_rule="pack:meters_pq:q_ac_3",
            )
        return TagAttribution(
            tag="Q_AC",
            confidence=0.94,
            evidence="Matched total AC reactive power",
            source_rule="pack:meters_pq:q_ac",
        )

    is_active_power = not is_non_power_measurement_name(low) and (
        bool(
            re.search(
                r"\b(?:(?:ac|output)\s+)?active\s+power\b|\bpuissance\s+active\b|"
                r"\bpotencia\s+activa\b|\bpotenza\s+attiva\b|\breal\s*power\b|\bpac\b|"
                r"\bactivepow|\bp_total\b|\btotal_power\b|\bwirkleistung\b|"
                r"\b(?<!zhengxiang\s)(?<!fanxiang\s)yougong(?:\s*gonglv|\s*l[123])?\b|"
                r"\bpuissance\s*(?:l[123]|phase\s*[123abc])\b",
                low,
            )
        )
        or (
            any(
                k in low
                for k in ("power", "puissance", "potencia", "potenza", "leistung", "gonglv")
            )
            and any(
                m in low
                for m in ("active", "activa", "attiva", "wirk", "import", "export", "yougong")
            )
            and not any(
                r in low
                for r in (
                    "reactive",
                    "reactiva",
                    "reattiva",
                    "apparent",
                    "aparente",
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
            and low.strip()
            in (
                "power",
                "active power",
                "output power",
                "puissance",
                "puissance ac",
                "potencia activa",
                "potenza attiva",
                "wirkleistung",
                "yougong",
                "yougong gonglv",
            )
        )
    )
    if is_active_power:
        if re.search(
            r"\b(?:phase\s*[a1]|line\s*[a1]|fase\s*[a1]|a\s*xiang)\b|\b(?:l1|pac1|activepow1)\b|\bl1_\d+\b",
            low,
        ):
            return TagAttribution(
                tag="P_AC_1",
                confidence=0.94,
                evidence="Matched phase 1 active power",
                source_rule="pack:meters_pq:p_ac_1",
            )
        if re.search(
            r"\b(?:phase\s*[b2]|line\s*[b2]|fase\s*[b2]|b\s*xiang)\b|\b(?:l2|pac2|activepow2)\b|\bl2_\d+\b",
            low,
        ):
            return TagAttribution(
                tag="P_AC_2",
                confidence=0.94,
                evidence="Matched phase 2 active power",
                source_rule="pack:meters_pq:p_ac_2",
            )
        if re.search(
            r"\b(?:phase\s*[c3]|line\s*[c3]|fase\s*[c3]|c\s*xiang)\b|\b(?:l3|pac3|activepow3)\b|\bl3_\d+\b",
            low,
        ):
            return TagAttribution(
                tag="P_AC_3",
                confidence=0.94,
                evidence="Matched phase 3 active power",
                source_rule="pack:meters_pq:p_ac_3",
            )
        return TagAttribution(
            tag="P_AC",
            confidence=0.94,
            evidence="Matched total AC active power",
            source_rule="pack:meters_pq:p_ac",
        )

    if any(
        k in low
        for k in (
            "apparent power",
            "puissance apparente",
            "potencia aparente",
            "potenza apparente",
            "scheinleistung",
            "shizai gonglv",
            "shizai",
        )
    ) or re.search(r"\b(?:sac|s_ac)\b", low):
        if re.search(r"\b(?:phase\s*[a1]|fase\s*[a1]|l1\b|sac1\b|a\s*xiang)", low):
            return TagAttribution(
                tag="S_AC_1",
                confidence=0.94,
                evidence="Matched phase 1 apparent power",
                source_rule="pack:meters_pq:s_ac_1",
            )
        if re.search(r"\b(?:phase\s*[b2]|fase\s*[b2]|l2\b|sac2\b|b\s*xiang)", low):
            return TagAttribution(
                tag="S_AC_2",
                confidence=0.94,
                evidence="Matched phase 2 apparent power",
                source_rule="pack:meters_pq:s_ac_2",
            )
        if re.search(r"\b(?:phase\s*[c3]|fase\s*[c3]|l3\b|sac3\b|c\s*xiang)", low):
            return TagAttribution(
                tag="S_AC_3",
                confidence=0.94,
                evidence="Matched phase 3 apparent power",
                source_rule="pack:meters_pq:s_ac_3",
            )
        return TagAttribution(
            tag="S_AC",
            confidence=0.94,
            evidence="Matched total AC apparent power",
            source_rule="pack:meters_pq:s_ac",
        )

    if (
        any(
            k in low
            for k in (
                "frequency",
                "frequence",
                "frecuencia",
                "frequenza",
                "gridfrequency",
                "frequenz",
                "netzfrequenz",
                "pinlv",
            )
        )
        or re.search(r"\bfac\b", low)
    ) and not is_non_freq_measurement_name(low):
        if re.search(r"\b(?:phase\s*[a1]|fase\s*[a1]|l1\b|a\s*xiang)", low):
            return TagAttribution(
                tag="FREQ_1",
                confidence=0.93,
                evidence="Matched phase 1 grid frequency",
                source_rule="pack:meters_pq:freq_1",
            )
        if re.search(r"\b(?:phase\s*[b2]|fase\s*[b2]|l2\b|b\s*xiang)", low):
            return TagAttribution(
                tag="FREQ_2",
                confidence=0.93,
                evidence="Matched phase 2 grid frequency",
                source_rule="pack:meters_pq:freq_2",
            )
        if re.search(r"\b(?:phase\s*[c3]|fase\s*[c3]|l3\b|c\s*xiang)", low):
            return TagAttribution(
                tag="FREQ_3",
                confidence=0.93,
                evidence="Matched phase 3 grid frequency",
                source_rule="pack:meters_pq:freq_3",
            )
        return TagAttribution(
            tag="FREQ",
            confidence=0.95,
            evidence="Matched grid frequency",
            source_rule="pack:meters_pq:freq",
        )

    if any(
        k in low
        for k in (
            "power factor",
            "facteur de puissance",
            "factor de potencia",
            "fattore di potenza",
            "cosphi",
            "cos_phi",
            "cos phi",
            "powerfactor",
            "facteur de decalage",
            "facteur de dephasage",
            "verschiebungsfaktor",
            "leistungsfaktor",
            "gonglv yinshu",
            "gonglvyinshu",
        )
    ) and not any(
        ex in low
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
            "declenchement",
            "nominal",
            "sensibilite",
        )
    ):
        if re.search(r"\b(?:phase\s*[a1]|fase\s*[a1]|l1\b|a\s*xiang)", low):
            return TagAttribution(
                tag="PF_1",
                confidence=0.93,
                evidence="Matched phase 1 power factor",
                source_rule="pack:meters_pq:pf_1",
            )
        if re.search(r"\b(?:phase\s*[b2]|fase\s*[b2]|l2\b|b\s*xiang)", low):
            return TagAttribution(
                tag="PF_2",
                confidence=0.93,
                evidence="Matched phase 2 power factor",
                source_rule="pack:meters_pq:pf_2",
            )
        if re.search(r"\b(?:phase\s*[c3]|fase\s*[c3]|l3\b|c\s*xiang)", low):
            return TagAttribution(
                tag="PF_3",
                confidence=0.93,
                evidence="Matched phase 3 power factor",
                source_rule="pack:meters_pq:pf_3",
            )
        return TagAttribution(
            tag="PF",
            confidence=0.94,
            evidence="Matched total power factor",
            source_rule="pack:meters_pq:pf",
        )

    return None


def _match_energy(low: str) -> TagAttribution | None:
    is_power_metric = any(
        p in low for p in ("power", "puissance", "potencia", "potenza", "leistung", "gonglv")
    ) and not any(u in low for u in ("kwh", "mwh", "wh"))
    is_energy = not is_power_metric and (
        any(
            k in low
            for k in (
                "energy",
                "energie",
                "energia",
                "yield",
                "ertrag",
                "fadianliang",
                "generation",
            )
        )
        or any(
            k in low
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
            k in low
            for k in (
                "wirkenergie",
                "bezugsenergie",
                "einspeiseenergie",
                "bezug",
                "einspeisung",
            )
        )
        or any(
            k in low
            for k in (
                "zhengxiang yougong",
                "fanxiang yougong",
                "maidian dianliang",
                "zong fadianliang",
                "rifadianliang",
                "prelevement",
            )
        )
        or (
            any(
                k in low
                for k in (
                    "import",
                    "export",
                    "feed-in",
                    "feedin",
                    "injection",
                    "immessa",
                    "prelevata",
                )
            )
            and any(
                u in low
                for u in (
                    "kwh",
                    "mwh",
                    "wh",
                    "index",
                    "compteur",
                    "meter",
                    "active",
                    "actif",
                    "injectee",
                    "total",
                    "day",
                    "daily",
                )
            )
        )
    )
    if not is_energy:
        return None

    if any(
        k in low
        for k in (
            "daily",
            "today",
            "jour",
            "diaria",
            "del dia",
            "giornaliera",
            "del giorno",
            "energyday",
            "tagesertrag",
            "tagesenergie",
            "heute",
            "rifadianliang",
            "dangri fadianliang",
            "jinri fadianliang",
        )
    ):
        return TagAttribution(
            tag="E_DAY",
            confidence=0.94,
            evidence="Matched daily energy yield",
            source_rule="pack:meters_pq:e_day",
        )

    if any(
        k in low
        for k in (
            "export",
            "exportee",
            "exportada",
            "esportata",
            "immessa",
            "reverse",
            "inverse",
            "negative",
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
            ph in low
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
        ) and not re.search(r"\b(?:l1|l2|l3)\b", low):
            return TagAttribution(
                tag="E_EXP",
                confidence=0.93,
                evidence="Matched exported active energy",
                source_rule="pack:meters_pq:e_exp",
            )

    if (
        any(
            k in low
            for k in (
                "import",
                "importee",
                "importada",
                "importata",
                "prelevata",
                "prelevement",
                "soutirage",
                "bezug",
                "bezugsenergie",
                "zhengxiang yougong",
                "zhengxiang dianliang",
                "conso",
            )
        )
        and "autoconso" not in low
    ):
        return TagAttribution(
            tag="E_IMP",
            confidence=0.93,
            evidence="Matched imported active energy",
            source_rule="pack:meters_pq:e_imp",
        )

    if any(
        k in low
        for k in (
            "total",
            "totale",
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
        if re.search(r"\b(?:phase\s*[a1]|fase\s*[a1]|l1\b)", low):
            return TagAttribution(
                tag="E_TOT_1",
                confidence=0.93,
                evidence="Matched phase 1 total energy",
                source_rule="pack:meters_pq:e_tot_1",
            )
        if re.search(r"\b(?:phase\s*[b2]|fase\s*[b2]|l2\b)", low):
            return TagAttribution(
                tag="E_TOT_2",
                confidence=0.93,
                evidence="Matched phase 2 total energy",
                source_rule="pack:meters_pq:e_tot_2",
            )
        if re.search(r"\b(?:phase\s*[c3]|fase\s*[c3]|l3\b)", low):
            return TagAttribution(
                tag="E_TOT_3",
                confidence=0.93,
                evidence="Matched phase 3 total energy",
                source_rule="pack:meters_pq:e_tot_3",
            )
        return TagAttribution(
            tag="E_TOT",
            confidence=0.94,
            evidence="Matched cumulative total energy",
            source_rule="pack:meters_pq:e_tot",
        )
    return None


def _match_display_aggregates(low: str, equipment_type: str) -> TagAttribution | None:
    eq_low = equipment_type.lower()
    if eq_low in ("display", "afficheur") or "display" in low:
        if "avoided" in low or "evite" in low or "co2" in low:
            if any(k in low for k in ("day", "daily", "jour")):
                return TagAttribution(
                    tag="AVOIDED_CO2_DAY",
                    confidence=0.90,
                    evidence="Matched daily avoided CO2 display metric",
                    source_rule="pack:meters_pq:co2_day",
                )
            return TagAttribution(
                tag="AVOIDED_CO2",
                confidence=0.90,
                evidence="Matched total avoided CO2 display metric",
                source_rule="pack:meters_pq:co2",
            )
        if "self-consumption" in low or "autoconso" in low:
            return TagAttribution(
                tag="SELF_CONSUMPTION_RATIO",
                confidence=0.90,
                evidence="Matched self-consumption ratio metric",
                source_rule="pack:meters_pq:self_conso",
            )
        if "consumption" in low or "conso" in low:
            return TagAttribution(
                tag="LOAD_P_AC",
                confidence=0.89,
                evidence="Matched site load active power metric",
                source_rule="pack:meters_pq:load_p_ac",
            )
    return None


def match_meters_pq(low: str, equipment_type: str = "Meter") -> TagAttribution | None:
    """Match AC electrical measurements, power quality, energy counters, and display aggregates."""
    for matcher in (
        _match_ac_voltage,
        _match_ac_current,
    ):
        res = matcher(low)
        if res is not None:
            return res

    res_pf = _match_power_freq_pf(low, equipment_type)
    if res_pf is not None:
        return res_pf

    res_en = _match_energy(low)
    if res_en is not None:
        return res_en

    return _match_display_aggregates(low, equipment_type)


__all__ = ["match_meters_pq"]
