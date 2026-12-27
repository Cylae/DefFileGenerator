"""Domain pack: Remote commands, device status, fault codes, identity, and FC/Action inference."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.metrology import classify_unit, normalize_unit_token
from DefFileGenerator.semantics.tags import TagAttribution


def match_command(
    clean_name: str,
    low: str,
    equipment_type: str = "Inverter",
    unit: str = "",
) -> TagAttribution | None:
    """Match remote control / setpoint command labels into canonical CMD_* tags."""
    if any(
        k in low
        for k in (
            "start inverter",
            "turn on",
            "demarrage onduleur",
            "demarrer onduleur",
            "mise en marche",
            "einschalten",
            "wechselrichter starten",
            "arrancar inversor",
            "encender inversor",
            "iniciar inversor",
            "avvio inverter",
            "accensione inverter",
            "kaiji",
        )
    ) or (
        re.search(r"\bpower\s+on\b", low)
        and not any(
            p in low
            for p in (
                "active power",
                "reactive power",
                "puissance",
                "potencia",
                "potenza",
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
        return TagAttribution(
            tag="CMD_ON",
            confidence=0.95,
            evidence=f"Matched remote start/power-on command pattern in '{clean_name}'",
            source_rule="pack:commands_status:cmd_on",
        )

    if any(
        k in low
        for k in (
            "stop inverter",
            "turn off",
            "power off",
            "arret onduleur",
            "arreter onduleur",
            "mise a l arret",
            "ausschalten",
            "wechselrichter stoppen",
            "detener inversor",
            "apagar inversor",
            "parar inversor",
            "arresto inverter",
            "spegnimento inverter",
            "tingji",
            "guanji",
        )
    ):
        return TagAttribution(
            tag="CMD_OFF",
            confidence=0.95,
            evidence=f"Matched remote stop/power-off command pattern in '{clean_name}'",
            source_rule="pack:commands_status:cmd_off",
        )

    if (
        "power limitation enable" in low
        or "power limit enable" in low
        or ("wmaxlim" in low and "ena" in low)
        or "ctrlpwr_ena" in low
        or "activation limitation puissance" in low
        or "habilitar limite potencia" in low
        or "abilitazione limite potenza" in low
        or "leistungsbegrenzung aktivieren" in low
    ):
        return TagAttribution(
            tag="CMD_P_ENA",
            confidence=0.94,
            evidence=f"Matched active power limit enable latch pattern in '{clean_name}'",
            source_rule="pack:commands_status:cmd_p_ena",
        )

    if "wmaxlimpct" in low and not any(
        suffix in low for suffix in ("ena", "win", "rmp", "rvrt", "sf")
    ):
        return TagAttribution(
            tag="CMD_P_AC_SET_PERCENT",
            confidence=0.95,
            evidence=f"Matched SunSpec WMaxLimPct percentage setpoint in '{clean_name}'",
            source_rule="pack:commands_status:cmd_p_pct_sunspec",
        )

    if "reactive power enable" in low or "varpct_ena" in low:
        return TagAttribution(
            tag="CMD_Q_ENA",
            confidence=0.94,
            evidence=f"Matched reactive power enable latch in '{clean_name}'",
            source_rule="pack:commands_status:cmd_q_ena",
        )

    if (
        "reactive power setpoint" in low
        or "consigne reactif" in low
        or "consigne puissance reactive" in low
        or "consigna potencia reactiva" in low
        or "setpoint potenza reattiva" in low
        or "blindleistung sollwert" in low
        or "cmdqpct" in low
        or "cmdangle" in low
    ):
        unit_tok = normalize_unit_token(unit)
        unit_cls = classify_unit(unit)
        if (
            "%" in clean_name
            or "percent" in low
            or "pct" in low
            or "pourcent" in low
            or "porcentaje" in low
            or "percentuale" in low
            or unit_tok == "%"
        ):
            return TagAttribution(
                tag="CMD_Q_AC_SET_PERCENT",
                confidence=0.93,
                evidence=f"Matched reactive power percentage setpoint in '{clean_name}'",
                source_rule="pack:commands_status:cmd_q_pct",
            )
        if (
            re.search(r"\b(?:kvar|var|abs|absolute|absolue|absolut|absoluta|assoluta)\b", low)
            or unit_cls == "reactive_power"
        ):
            return TagAttribution(
                tag="CMD_Q_AC_SET_ABS",
                confidence=0.93,
                evidence=f"Matched reactive power absolute setpoint in '{clean_name}'",
                source_rule="pack:commands_status:cmd_q_abs",
            )
        return TagAttribution(
            tag="CMD_Q_AC_SET_PERCENT",
            confidence=0.88,
            evidence=f"Matched reactive power setpoint (default %) in '{clean_name}'",
            source_rule="pack:commands_status:cmd_q_pct_default",
        )

    if any(
        k in low
        for k in (
            "power limit",
            "power limitation",
            "cmdpwr",
            "set active power",
            "consigne puissance active",
            "consigne de puissance",
            "consigna de potencia",
            "limite de potencia",
            "setpoint potenza attiva",
            "limite potenza attiva",
            "wirkleistungsbegrenzung",
        )
    ) or re.search(r"\b(?:ac\s+)?active\s+power\s+(?:limitation|setpoint|limit|ratio)\b", low):
        unit_tok = normalize_unit_token(unit)
        unit_cls = classify_unit(unit)
        if (
            "%" in clean_name
            or "percent" in low
            or "pct" in low
            or "ratio" in low
            or "pourcent" in low
            or "porcentaje" in low
            or "percentuale" in low
            or unit_tok == "%"
        ):
            return TagAttribution(
                tag="CMD_P_AC_SET_PERCENT",
                confidence=0.93,
                evidence=f"Matched active power percentage limit/setpoint in '{clean_name}'",
                source_rule="pack:commands_status:cmd_p_pct",
            )
        if (
            re.search(r"\b(?:kw|mw|w|abs|absolute|absolue|absolut|absoluta|assoluta)\b", low)
            or unit_cls == "active_power"
        ):
            return TagAttribution(
                tag="CMD_P_AC_SET_ABS",
                confidence=0.93,
                evidence=f"Matched active power absolute limit/setpoint in '{clean_name}'",
                source_rule="pack:commands_status:cmd_p_abs",
            )
        return TagAttribution(
            tag="CMD_P_AC_SET_PERCENT",
            confidence=0.88,
            evidence=f"Matched active power limit/setpoint (default %) in '{clean_name}'",
            source_rule="pack:commands_status:cmd_p_pct_default",
        )

    if (
        "ramp time" in low
        or "temps de rampe" in low
        or "tiempo de rampa" in low
        or "tempo di rampa" in low
    ):
        return TagAttribution(
            tag="CMD_RAMP_TIME_S",
            confidence=0.93,
            evidence=f"Matched ramp time command parameter in '{clean_name}'",
            source_rule="pack:commands_status:cmd_ramp",
        )

    if "revert time" in low or "timeout period" in low:
        return TagAttribution(
            tag="CMD_REVERT_TIME_S",
            confidence=0.93,
            evidence=f"Matched revert timeout command parameter in '{clean_name}'",
            source_rule="pack:commands_status:cmd_revert",
        )

    if (
        "power factor setpoint" in low
        or "consigne facteur de puissance" in low
        or "consigna factor de potencia" in low
        or "setpoint fattore di potenza" in low
        or "cmdpf" in low
    ):
        return TagAttribution(
            tag="CMD_PF",
            confidence=0.93,
            evidence=f"Matched power factor setpoint command in '{clean_name}'",
            source_rule="pack:commands_status:cmd_pf",
        )

    if "commit" in low and not re.search(r"\b(?:git|hash|sha\d*|timestamp)\b", low):
        return TagAttribution(
            tag="CMD_COMMIT",
            confidence=0.92,
            evidence=f"Matched parameter commit command in '{clean_name}'",
            source_rule="pack:commands_status:cmd_commit",
        )

    _ = equipment_type
    return None


def match_identity_and_status(
    low: str,
    equipment_type: str = "Inverter",
) -> TagAttribution | None:
    """Match device state, fault codes, serial/model/manufacturer, and Modbus unit ID."""
    _ = equipment_type
    if low.strip() in (
        "etat",
        "operating state",
        "inverter state",
        "device status",
        "status",
        "betriebszustand",
        "geratestatus",
        "estado operativo",
        "estado del inversor",
        "stato operativo",
        "stato inverter",
        "yunxing zhuangtai",
        "zhuangtai",
    ):
        return TagAttribution(
            tag="STATE",
            confidence=0.92,
            evidence=f"Matched canonical operating state label '{low.strip()}'",
            source_rule="pack:commands_status:state",
        )

    if any(
        k in low
        for k in (
            "fault code",
            "error code",
            "code defaut",
            "code erreur",
            "codigo de fallo",
            "codigo de error",
            "codice guasto",
            "codice errore",
            "fehlercode",
            "guzhang daima",
        )
    ):
        return TagAttribution(
            tag="FAULT_CODE",
            confidence=0.91,
            evidence="Matched canonical fault/error code label",
            source_rule="pack:commands_status:fault_code",
        )

    if any(
        k in low
        for k in (
            "serial number",
            "numero de serie",
            "numero di serie",
            "device_sn",
            "seriennummer",
            "xuliehao",
            "matricola",
        )
    ) or re.search(r"\b(?:sn|s/n)\b", low):
        return TagAttribution(
            tag="SERIAL",
            confidence=0.95,
            evidence="Matched serial number identity label",
            source_rule="pack:commands_status:serial",
        )

    if any(
        k in low
        for k in (
            "model",
            "modele",
            "product model",
            "device model",
            "modell",
            "modelo",
            "modello",
            "xinghao",
        )
    ) and not any(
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
        return TagAttribution(
            tag="MODEL",
            confidence=0.94,
            evidence="Matched device model identity label",
            source_rule="pack:commands_status:model",
        )

    if any(
        k in low
        for k in (
            "manufacturer",
            "constructeur",
            "fabricant",
            "fabricante",
            "produttore",
            "costruttore",
            "hersteller",
            "changjia",
            "zhizaoshang",
        )
    ):
        return TagAttribution(
            tag="MANUFACTURER",
            confidence=0.94,
            evidence="Matched manufacturer identity label",
            source_rule="pack:commands_status:manufacturer",
        )

    if any(
        k in low
        for k in (
            "modbus address",
            "slave address",
            "adresse modbus",
            "slave id",
            "gerateadresse",
            "direccion modbus",
            "id esclavo",
            "indirizzo modbus",
            "shebei dizhi",
        )
    ):
        return TagAttribution(
            tag="UNIT_ID",
            confidence=0.94,
            evidence="Matched Modbus slave/unit ID label",
            source_rule="pack:commands_status:unit_id",
        )

    return None


def infer_action_code(name: str, fc: str | int = 4, rw_field: str = "") -> str:
    """Determine the WebdynSunPM Action code ('0', '1', '9', or '4')."""
    n_lower = name.lower().strip()
    rw_lower = str(rw_field).lower().strip()
    fc_str = "" if isinstance(fc, bool) else str(fc).strip()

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
        or "registro de entrada" in t_lower
        or "registro di ingresso" in t_lower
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
            "registro de retencion",
            "registro di mantenimento",
        )
    ):
        return "3"
    if "coil" in t_lower or "bobina" in t_lower:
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


__all__ = [
    "infer_action_code",
    "match_command",
    "match_identity_and_status",
    "parse_function_code_from_text",
]
