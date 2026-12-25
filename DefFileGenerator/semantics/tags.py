"""SunPM canonical tag definitions, legacy normalization, and DatasetKnowledge container."""

from __future__ import annotations

import json
import math
import os
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class TagAttribution:
    """Explainable SunPM tag inference result with bounded confidence and evidence."""

    tag: str
    confidence: float
    evidence: str
    source_rule: str

    def __post_init__(self) -> None:
        if not math.isfinite(self.confidence):
            raise ValueError(f"TagAttribution confidence must be finite, got {self.confidence!r}")
        clamped = 0.0 if not self.tag else max(0.0, min(1.0, float(self.confidence)))
        object.__setattr__(self, "confidence", round(clamped, 4))

    def as_tuple(self) -> tuple[str, float, str]:
        """Return the compact ``(tag, confidence, evidence)`` 3-tuple."""
        return (self.tag, self.confidence, self.evidence)


SUNPM_LEGACY_TO_CANONICAL: dict[str, str] = {
    "RealPower": "P_AC",
    "Pac-Tag": "P_AC",
    "ActivePowSumkW": "P_AC",
    "ActivePow1kW": "P_AC_1",
    "ActivePow2kW": "P_AC_2",
    "ActivePow3kW": "P_AC_3",
    "ReactivePower": "Q_AC",
    "ReactivePowSumkW": "Q_AC",
    "ReactivePow1kW": "Q_AC_1",
    "ReactivePow2kW": "Q_AC_2",
    "ReactivePow3kW": "Q_AC_3",
    "EnergyTotal": "E_TOT",
    "TotalEnergy": "E_TOT",
    "Eac-Tag": "E_TOT",
    "EnergyDay": "E_DAY",
    "DailyEnergy": "E_DAY",
    "EacDay-Tag": "E_DAY",
    "GridFrequency": "FREQ",
    "GridFrequency1": "FREQ_1",
    "GridFrequency2": "FREQ_2",
    "GridFrequency3": "FREQ_3",
    "CosPhi": "PF",
    "cosPHI": "PF",
    "Power Factor": "PF",
    "NominalPower": "P_RATED",
    "DisplayModel": "MODEL",
    "DisplaySerial": "SERIAL",
    "DisplaySerialNumber": "SERIAL",
    "serialNumber": "SERIAL",
    "ManufacturerStr": "MANUFACTURER",
    "SlaveAddress": "UNIT_ID",
    "DeviceAddr": "UNIT_ID",
    "PAC": "P_AC",
    "WattHours": "E_TOT",
    "P_PV": "P_DC",
    "P_BAT": "P_DC",
    "V_BAT": "U_DC",
    "I_BAT": "I_DC",
    "V_CELL_MAX": "U_CELL_MAX",
    "V_CELL_MIN": "U_CELL_MIN",
    "total_discharge_energy": "E_TOT",
    "U_AC_L1": "U_AC_1",
    "U_AC_L2": "U_AC_2",
    "U_AC_L3": "U_AC_3",
    "I_AC_L1": "I_AC_1",
    "I_AC_L2": "I_AC_2",
    "I_AC_L3": "I_AC_3",
    "P_AC_L1": "P_AC_1",
    "P_AC_L2": "P_AC_2",
    "P_AC_L3": "P_AC_3",
    "Q_AC_L1": "Q_AC_1",
    "Q_AC_L2": "Q_AC_2",
    "Q_AC_L3": "Q_AC_3",
    "S_AC_L1": "S_AC_1",
    "S_AC_L2": "S_AC_2",
    "S_AC_L3": "S_AC_3",
    "FREQ_L1": "FREQ_1",
    "FREQ_L2": "FREQ_2",
    "FREQ_L3": "FREQ_3",
    "PF_L1": "PF_1",
    "PF_L2": "PF_2",
    "PF_L3": "PF_3",
    "E_TOT_L1": "E_TOT_1",
    "E_TOT_L2": "E_TOT_2",
    "E_TOT_L3": "E_TOT_3",
    "cmdOn": "CMD_ON",
    "cmdOff": "CMD_OFF",
    "cmdPwrPercent": "CMD_P_AC_SET_PERCENT",
    "cmdPowerPercent": "CMD_P_AC_SET_PERCENT",
    "cmdPwr": "CMD_P_AC_SET_ABS",
    "WMaxLim_Ena": "CMD_P_ENA",
    "WMaxLimEna": "CMD_P_ENA",
    "CtrlPwr_Ena": "CMD_P_ENA",
    "WMaxLimPct_RmpTms": "CMD_RAMP_TIME_S",
    "WMaxLimPct_RvrtTms": "CMD_REVERT_TIME_S",
    "cmdQPct": "CMD_Q_PERCENT",
    "cmdAngle": "CMD_Q_ANGLE",
    "VArPct_Ena": "CMD_Q_ENA",
    "VArPct_Mod": "CMD_Q_MODE",
    "VArPct_RmpTms": "CMD_Q_RAMP_TIME_S",
    "VArPct_RvrtTms": "CMD_Q_REVERT_TIME_S",
    "cmdPF": "CMD_PF",
    "cmdPFint": "CMD_PF_INT",
    "OutPFSet": "CMD_PF",
    "OutPFSet_Ena": "CMD_PF_ENA",
    "OutPFSet_RmpTms": "CMD_PF_RAMP_TIME_S",
    "OutPFSet_RvrtTms": "CMD_PF_REVERT_TIME_S",
    "Commit": "CMD_COMMIT",
    "Carb-Tag": "AVOIDED_CO2",
    "CarbDay-Tag": "AVOIDED_CO2_DAY",
    "AutoConso-Tag": "SELF_CONSUMPTION_RATIO",
    "Conso-Tag": "LOAD_P_AC",
    "charge.state": "SOC",
    "charge.health": "SOH",
    "temperature.battery": "TEMP",
    "voltage.battery": "U_DC",
    "irradiance": "POA",
    "irradiance.horizontal": "GHI",
    "temperature.ambient": "TEMP_AMB",
    "temperature.cells": "TEMP_CELL",
    "energy.export": "E_EXP",
    "energy.import": "E_IMP",
    "B_SoC": "SOC",
    "B_SoH": "SOH",
    "B_TEMP": "TEMP",
    "B_U_DC": "U_DC",
}

SUNPM_CANONICAL_TAGS: set[str] = {
    "P_AC",
    "P_AC_1",
    "P_AC_2",
    "P_AC_3",
    "Q_AC",
    "Q_AC_1",
    "Q_AC_2",
    "Q_AC_3",
    "S_AC",
    "S_AC_1",
    "S_AC_2",
    "S_AC_3",
    "U_AC",
    "U_AC_1",
    "U_AC_2",
    "U_AC_3",
    "U_AC_L1L2",
    "U_AC_L2L3",
    "U_AC_L3L1",
    "U_LE_AC_1",
    "U_LE_AC_2",
    "U_LE_AC_3",
    "U_NE",
    "I_AC",
    "I_AC_1",
    "I_AC_2",
    "I_AC_3",
    "FREQ",
    "FREQ_1",
    "FREQ_2",
    "FREQ_3",
    "PF",
    "PF_1",
    "PF_2",
    "PF_3",
    "E_DAY",
    "E_TOT",
    "E_TOT_1",
    "E_TOT_2",
    "E_TOT_3",
    "E_EXP",
    "E_EXP_1",
    "E_EXP_2",
    "E_EXP_3",
    "E_IMP",
    "E_IMP_1",
    "E_IMP_2",
    "E_IMP_3",
    "ES",
    "ES_1",
    "ES_2",
    "ES_3",
    "ES_EXP",
    "ES_IMP",
    "EQ",
    "EQ_1",
    "EQ_2",
    "EQ_3",
    "EQ_EXP",
    "EQ_IMP",
    "P_RATED",
    "Q_RATED",
    "U_DC",
    "I_DC",
    "P_DC",
    "U_DC_NE",
    "U_DC_PE",
    "TEMP_INT",
    "R_ISO",
    "TOT",
    "SERIAL",
    "MODEL",
    "MANUFACTURER",
    "UNIT_ID",
    "CMD_ON",
    "CMD_OFF",
    "CMD_P_AC_SET_PERCENT",
    "CMD_P_AC_SET_ABS",
    "CMD_P_AC_LIM_PERCENT",
    "CMD_P_AC_LIM_ABS",
    "CMD_P_ENA",
    "CMD_P_MODE",
    "CMD_RAMP_TIME_S",
    "CMD_REVERT_TIME_S",
    "CMD_Q_AC_LIM_PERCENT",
    "CMD_Q_AC_LIM_ABS",
    "CMD_Q_AC_SET_PERCENT",
    "CMD_Q_AC_SET_ABS",
    "CMD_Q_ENA",
    "CMD_Q_MODE",
    "CMD_Q_PERCENT",
    "CMD_Q_ANGLE",
    "CMD_Q_RAMP_TIME_S",
    "CMD_Q_REVERT_TIME_S",
    "CMD_PF",
    "CMD_PF_INT",
    "CMD_PF_ENA",
    "CMD_PF_RAMP_TIME_S",
    "CMD_PF_REVERT_TIME_S",
    "CMD_COMMIT",
    "CMD_BATTERY",
    "POA",
    "GHI",
    "TEMP_AMB",
    "TEMP_CELL",
    "WIND_SPEED",
    "WIND_BEARING",
    "HUMIDITY",
    "PRESSURE",
    "RAIN",
    "SOC",
    "SOH",
    "TEMP",
    "TEMP_MAX",
    "TEMP_MIN",
    "U_CELL_MAX",
    "U_CELL_MIN",
    "STATE",
    "STATE_1",
    "FAULT_CODE",
    "AVOIDED_CO2",
    "AVOIDED_CO2_DAY",
    "SELF_CONSUMPTION_RATIO",
    "LOAD_P_AC",
}


def normalize_tag_to_sunpm(tag: str) -> str:
    """Normalize any legacy or synonym Webdyn tag to its canonical SunPM standard tag."""
    if not tag:
        return ""
    t_clean = tag.strip()
    if t_clean in SUNPM_LEGACY_TO_CANONICAL:
        return SUNPM_LEGACY_TO_CANONICAL[t_clean]

    t_lower = t_clean.lower()
    for legacy, canonical in SUNPM_LEGACY_TO_CANONICAL.items():
        if legacy.lower() == t_lower:
            return canonical

    return t_clean


def is_canonical_sunpm_tag(tag: str) -> bool:
    """Check whether a tag conforms to the official canonical Webdyn SunPM standard."""
    if not tag:
        return False
    if tag in SUNPM_CANONICAL_TAGS:
        return True
    if tag.startswith("ALARM_") and tag[6:].isdigit():
        return True
    if tag.startswith("STATE_") and tag[6:].isdigit():
        return True
    for pref in (
        "U_DC_MPPT_",
        "I_DC_MPPT_",
        "P_DC_MPPT_",
        "U_DC_STRING_",
        "I_DC_STRING_",
    ):
        if tag.startswith(pref) and tag[len(pref) :].isdigit():
            return True
    return bool(re.match(r"^[IUP]_DC_\d+$", tag))


TAG_MATCHERS: list[tuple[str, re.Pattern[str]]] = [
    (
        "RealPower",
        re.compile(
            r"^(?:total\s+)?(?:ac\s+)?(?:output\s+)?active\s+power(?:\s+sum)?$|"
            r"^(?:puissance\s+active\s+totale|activepowsumkw|p_total|total_active_power|realpower|pac)$",
            re.IGNORECASE,
        ),
    ),
    (
        "EnergyTotal",
        re.compile(
            r"^(?:total\s+)?(?:cumulative\s+)?(?:ac\s+)?(?:discharging\s+)?energy(?:\s+(?:total|yield|delivered))?$|"
            r"^(?:system\s+life\s+kwh|total\s+forward\s+active\s+energy|energie\s+totale|energytotal|e_total|eac_total)$",
            re.IGNORECASE,
        ),
    ),
    (
        "EnergyDay",
        re.compile(
            r"^(?:daily\s+)?(?:ac\s+)?(?:discharging\s+)?energy(?:\s+(?:yield|of\s+current\s+day|today|daily))?$|"
            r"^(?:daily\s+power\s+generation|energie\s+du\s+jour|energyday|e_day|today_energy)$",
            re.IGNORECASE,
        ),
    ),
    (
        "NominalPower",
        re.compile(
            r"^(?:rated\s+power(?:\s*\(pn\))?|nominal\s+active\s+power|puissance\s+nominale|nominalpower|p_rated)$",
            re.IGNORECASE,
        ),
    ),
    (
        "GridFrequency",
        re.compile(
            r"^(?:grid\s+)?frequency$|^(?:fréquence\s+réseau|gridfrequency|fac|freq_grid)$",
            re.IGNORECASE,
        ),
    ),
    (
        "CosPhi",
        re.compile(
            r"^(?:total\s+)?power\s+factor$|^(?:facteur\s+de\s+puissance|cosphi|cos_phi|pf)$",
            re.IGNORECASE,
        ),
    ),
    (
        "DisplayModel",
        re.compile(
            r"^(?:model(?:\s+name)?|device\s+model|product\s+model|modèle)$",
            re.IGNORECASE,
        ),
    ),
    (
        "DisplaySerialNumber",
        re.compile(
            r"^(?:serial\s+number|sn|numéro\s+de\s+série|device_sn)$",
            re.IGNORECASE,
        ),
    ),
    (
        "cmdPwrPercent",
        re.compile(
            r"^(?:set\s+(?:the\s+)?active\s+power(?:\s+ratio)?|power_limitation_pct|limitpower|cmdpwrpercent)$",
            re.IGNORECASE,
        ),
    ),
    (
        "cmdOn",
        re.compile(
            r"^(?:power\s+on|turn\s*on(?:\s+command)?|on/off|start\s*inverter)$",
            re.IGNORECASE,
        ),
    ),
    (
        "cmdOff",
        re.compile(
            r"^(?:power\s+off|turn\s*off(?:\s+command)?|stop\s*inverter|reboot\s+inverter)$",
            re.IGNORECASE,
        ),
    ),
]


def infer_webdyn_tag(variable_name: str, existing_tag: str = "") -> str:
    """Infer canonical legacy Webdyn variable Tag based on variable name patterns."""
    if existing_tag:
        return existing_tag

    clean_name = variable_name.strip()
    if " - " in clean_name:
        clean_name = clean_name.split(" - ", 1)[1].strip()

    for tag, pattern in TAG_MATCHERS:
        if pattern.search(clean_name):
            return tag
    return ""


_CJK_GLOSSARY: tuple[tuple[str, str], ...] = tuple(
    sorted(
        (
            ("水平面总辐照度", " global horizontal irradiance "),
            ("水平辐照度", " global horizontal irradiance "),
            ("斜面辐照度", " plane of array irradiance "),
            ("倾斜面辐照度", " plane of array irradiance "),
            ("总辐照度", " irradiance "),
            ("辐照度", " irradiance "),
            ("总辐射", " irradiance "),
            ("正向有功总电能", " import active energy "),
            ("反向有功总电能", " export active energy "),
            ("正向有功电量", " import active energy "),
            ("反向有功电量", " export active energy "),
            ("正向有功电能", " import active energy "),
            ("反向有功电能", " export active energy "),
            ("当日发电量", " daily energy "),
            ("今日发电量", " daily energy "),
            ("日发电量", " daily energy "),
            ("累计发电量", " total energy "),
            ("总发电量", " total energy "),
            ("发电量", " energy yield "),
            ("有功功率限制", " active power limit "),
            ("无功功率设定", " reactive power setpoint "),
            ("额定有功功率", " rated active power "),
            ("直流母线电压", " dc bus voltage "),
            ("直流母线电流", " dc bus current "),
            ("直流母线", " dc bus "),
            ("直流电压", " dc voltage "),
            ("直流电流", " dc current "),
            ("直流功率", " dc power "),
            ("交流电压", " ac voltage "),
            ("交流电流", " ac current "),
            ("电网频率", " grid frequency "),
            ("电网电压", " grid voltage "),
            ("电网电流", " grid current "),
            ("有功功率", " active power "),
            ("无功功率", " reactive power "),
            ("视在功率", " apparent power "),
            ("额定功率", " rated power "),
            ("功率因数", " power factor "),
            ("功率限制", " power limit "),
            ("单体最高电压", " cell max voltage "),
            ("最高单体电压", " cell max voltage "),
            ("单体最低电压", " cell min voltage "),
            ("最低单体电压", " cell min voltage "),
            ("电池剩余电量", " battery state of charge "),
            ("剩余电量", " state of charge "),
            ("荷电状态", " state of charge "),
            ("电池健康状态", " battery state of health "),
            ("健康状态", " state of health "),
            ("电池温度", " battery temperature "),
            ("环境温度", " ambient temperature "),
            ("室外温度", " outdoor temperature "),
            ("组件温度", " cell module temperature "),
            ("背板温度", " cell module temperature "),
            ("内部温度", " internal temperature "),
            ("机箱温度", " internal temperature "),
            ("散热器温度", " heatsink temperature "),
            ("最高温度", " max temperature "),
            ("最低温度", " min temperature "),
            ("绝缘电阻", " insulation resistance "),
            ("绝缘阻抗", " insulation resistance "),
            ("运行时间", " total operating time "),
            ("运行状态", " operating state "),
            ("工作状态", " operating state "),
            ("充电状态", " charging state "),
            ("设备状态", " device status "),
            ("故障代码", " fault code "),
            ("错误代码", " error code "),
            ("故障码", " fault code "),
            ("序列号", " serial number "),
            ("制造商", " manufacturer "),
            ("通讯地址", " modbus address "),
            ("从站地址", " slave address "),
            ("设备地址", " modbus address "),
            ("相对湿度", " relative humidity "),
            ("大气压力", " barometric pressure "),
            ("降雨量", " rainfall "),
            ("充电桩", " evse "),
            ("充电枪", " evse "),
            ("逆变器", " inverter "),
            ("变频器", " vfd "),
            ("热泵", " heat pump "),
            ("供水温度", " supply temperature "),
            ("回水温度", " return temperature "),
            ("电池", " battery "),
            ("电表", " meter "),
            ("组串", " string "),
            ("线电压", " line voltage "),
            ("相电压", " phase voltage "),
            ("AB线", " l1-l2 "),
            ("BC线", " l2-l3 "),
            ("CA线", " l3-l1 "),
            ("A相", " phase a "),
            ("B相", " phase b "),
            ("C相", " phase c "),
            ("1相", " phase 1 "),
            ("2相", " phase 2 "),
            ("3相", " phase 3 "),
            ("风速", " wind speed "),
            ("风向", " wind direction "),
            ("湿度", " humidity "),
            ("气压", " pressure "),
            ("雨量", " rainfall "),
            ("频率", " frequency "),
            ("电压", " voltage "),
            ("电流", " current "),
            ("功率", " power "),
            ("温度", " temperature "),
            ("电能", " energy "),
            ("电量", " energy "),
            ("型号", " model "),
            ("厂家", " manufacturer "),
            ("告警", " alarm "),
            ("报警", " alarm "),
            ("开机", " start inverter "),
            ("启动", " start inverter "),
            ("关机", " stop inverter "),
            ("停机", " stop inverter "),
        ),
        key=lambda item: len(item[0]),
        reverse=True,
    )
)
_HAS_CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def _expand_cjk_terms(text: str) -> str:
    if not text or not _HAS_CJK_RE.search(text):
        return text
    out = text
    for zh, en in _CJK_GLOSSARY:
        if zh in out:
            out = out.replace(zh, en)
    return out


def fold_unicode_ascii(text: str) -> str:
    """Fold Unicode text via CJK expansion + NFKD combining-mark stripping BEFORE ASCII filtering."""
    if not text:
        return ""
    expanded = _expand_cjk_terms(text)
    expanded = (
        expanded.replace("\u00df", "ss")
        .replace("\u1e9e", "ss")
        .replace("\u00f8", "o")
        .replace("\u00d8", "o")
        .replace("\u03c6", "phi")
        .replace("\u03a6", "phi")
        .replace("\u2103", " degc ")
        .replace("\u2109", " degf ")
    )
    decomposed = unicodedata.normalize("NFKD", expanded)
    return "".join(c for c in decomposed if not unicodedata.combining(c))


def normalize_multilingual_text(text: str) -> str:
    """Normalize multilingual EN/FR/DE/ES/IT/CN-EN labels into folded lowercase text."""
    if not text:
        return ""
    folded = fold_unicode_ascii(text).lower()
    return re.sub(r"\s+", " ", folded).strip()


def clean_variable_key(name: str) -> str:
    """Normalize variable name into a clean alphanumeric lookup token."""
    if not name:
        return ""
    n = fold_unicode_ascii(name).strip().lower()
    n = re.sub(r"^[0-9]+#\s*", "", n)
    n = re.sub(r"^[a-z0-9_-]+\s*-\s*", "", n)
    n = re.sub(
        r"^(?:inverter|onduleur|inv|wechselrichter|nibianqi|inversor|convertitore)[\s_]+",
        "",
        n,
    )
    n = re.sub(r"[\(\[\{][^\)\]\}]*[\)\]\}]", "", n)
    n = n.replace("_", " ")
    n = re.sub(r"[^\w\s]", " ", n)
    n = re.sub(r"\s+", " ", n).strip()
    return n


TEMPORAL_CURRENT_RE = re.compile(
    r"\bcurrent\s+(?:day|month|year|total|active|reactive|apparent|power|energy|demand|"
    r"state|status|fault|alarm|time|date|version|value|mode|tariff|period|yield|generation|session)\b"
)
SCALE_FACTOR_RE = re.compile(r"(?:^sf_|_sf$|\bscale\s*factor\b)")
NON_AC_CURRENT_TERMS: tuple[str, ...] = (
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
    "corriente continua",
    "corrente continua",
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
    "limit",
    "limitation",
    "setpoint",
    "failsafe",
    "settable",
)
NON_AC_VOLTAGE_TERMS: tuple[str, ...] = (
    "thd",
    "harmonic",
    "unbalance",
    "setting",
    "frequency",
    "frequence",
    "frecuencia",
    "frequenza",
    "frequenz",
    "pinlv",
)
NON_POWER_MEASUREMENT_TERMS: tuple[str, ...] = (
    "%",
    "percent",
    "pct",
    "porcentaje",
    "percentuale",
    "pourcent",
    "regulation",
    "regolazione",
    "regulacion",
    "reference",
    "referencia",
    "riferimento",
    "adjust",
    "ajuste",
    "management",
    "derating",
    "limit",
    "limite",
    "setpoint",
    "setting",
    "consigne",
    "consigna",
    "ratio",
    "demand",
    "demanda",
    "energy",
    "energia",
    "energie",
    "kwh",
    "mwh",
    "kvarh",
    "varh",
    "tariff",
    "tarif",
    "temp",
    "temperature",
    "temperatura",
)
NON_FREQ_MEASUREMENT_TERMS: tuple[str, ...] = (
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
    "compressor",
)
PHASE_TO_PHASE_TERMS: tuple[str, ...] = (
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
    "entre fases",
    "tra fasi",
    "concatenata",
    "l1 et l2",
    "l2 et l3",
    "l3 et l1",
    "l1 y l2",
    "l2 y l3",
    "l3 y l1",
    "l1 e l2",
    "l2 e l3",
    "l3 e l1",
    "l2 contre l3",
    "l3 contre l1",
    "l1 contre l2",
    "composee",
)
PER_PHASE_TERMS: tuple[str, ...] = (
    "phase a",
    "phase b",
    "phase c",
    "phase 1",
    "phase 2",
    "phase 3",
    "fase a",
    "fase b",
    "fase c",
    "fase 1",
    "fase 2",
    "fase 3",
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
    "linea 1",
    "linea 2",
    "linea 3",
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


def clean_variable_label(name: str) -> str:
    """Strip leading equipment/device prefix separated by ' - '."""
    clean = name.strip()
    if " - " in clean:
        clean = clean.split(" - ", 1)[1].strip()
    return clean


def is_non_ac_current_name(low: str) -> bool:
    """Return True when a folded label denotes DC/harmonic/limit/temporal non-AC current."""
    if any(k in low for k in NON_AC_CURRENT_TERMS) or bool(re.search(r"\bwh\b", low)):
        return True
    if (
        "current" in low
        and not any(
            k in low
            for k in ("courant", "iac", "i_ac", "strom", "dianliu", "corriente", "corrente")
        )
        and TEMPORAL_CURRENT_RE.search(low)
    ):
        return True
    return False


def is_non_ac_voltage_name(low: str) -> bool:
    """Return True when a folded label denotes THD/harmonic/unbalance/setting voltage."""
    return any(k in low for k in NON_AC_VOLTAGE_TERMS)


def is_non_power_measurement_name(low: str) -> bool:
    """Return True when a folded label denotes power limits/setpoints/energy rather than power."""
    return any(k in low for k in NON_POWER_MEASUREMENT_TERMS) or bool(re.search(r"\bwh\b", low))


def is_non_freq_measurement_name(low: str) -> bool:
    """Return True when a folded label denotes frequency control flags/settings."""
    return any(k in low for k in NON_FREQ_MEASUREMENT_TERMS)


class DatasetKnowledge:
    """Knowledge container trained on real Modbus definition datasets."""

    def __init__(self) -> None:
        self.name_to_tag: dict[str, str] = {}
        self._name_tag_votes: dict[str, Counter[str]] = defaultdict(Counter)
        self.tag_counts: Counter[str] = Counter()
        self.metric_units: dict[str, Counter[str]] = defaultdict(Counter)
        self.metric_types: dict[str, Counter[str]] = defaultdict(Counter)
        self.metric_actions: dict[str, Counter[str]] = defaultdict(Counter)
        self.total_definitions_mined: int = 0
        self.total_registers_mined: int = 0

    def learn_entry(
        self,
        name: str,
        tag: str,
        dtype: str = "",
        unit: str = "",
        action: str = "",
    ) -> None:
        if not name:
            return
        key = clean_variable_key(name)
        if not key:
            return

        if tag:
            canonical_tag = normalize_tag_to_sunpm(tag)
            if canonical_tag:
                votes = self._name_tag_votes[key]
                if not votes and key in self.name_to_tag:
                    votes[self.name_to_tag[key]] += 1
                votes[canonical_tag] += 1
                self.name_to_tag[key] = votes.most_common(1)[0][0]
                self.tag_counts[canonical_tag] += 1
                if unit:
                    self.metric_units[canonical_tag][unit.strip()] += 1
                if dtype:
                    self.metric_types[canonical_tag][dtype.strip().upper()] += 1
                if action:
                    self.metric_actions[canonical_tag][action.strip()] += 1

    record_variable = learn_entry

    def get_learned_tag(self, name: str) -> str:
        key = clean_variable_key(name)
        return self.name_to_tag.get(key, "")

    def _resolve_tag(self, tag_or_name: str) -> str:
        if tag_or_name in self.metric_units or tag_or_name in self.tag_counts:
            return tag_or_name
        return self.get_learned_tag(tag_or_name)

    def get_metric_units(self, tag_or_name: str) -> dict[str, int]:
        tag = self._resolve_tag(tag_or_name)
        return dict(self.metric_units.get(tag, {}))

    def get_metric_types(self, tag_or_name: str) -> dict[str, int]:
        tag = self._resolve_tag(tag_or_name)
        return dict(self.metric_types.get(tag, {}))

    def get_metric_actions(self, tag_or_name: str) -> dict[str, int]:
        tag = self._resolve_tag(tag_or_name)
        return dict(self.metric_actions.get(tag, {}))

    def to_dict(self) -> dict[str, Any]:
        return {
            "name_to_tag": self.name_to_tag,
            "tag_counts": dict(self.tag_counts),
            "metric_units": {k: dict(v) for k, v in self.metric_units.items()},
            "metric_types": {k: dict(v) for k, v in self.metric_types.items()},
            "metric_actions": {k: dict(v) for k, v in self.metric_actions.items()},
            "total_definitions_mined": self.total_definitions_mined,
            "total_registers_mined": self.total_registers_mined,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> DatasetKnowledge:
        inst = cls()
        inst.name_to_tag = data.get("name_to_tag", {})
        inst.tag_counts = Counter(data.get("tag_counts", {}))
        inst.metric_units = defaultdict(
            Counter, {k: Counter(v) for k, v in data.get("metric_units", {}).items()}
        )
        inst.metric_types = defaultdict(
            Counter, {k: Counter(v) for k, v in data.get("metric_types", {}).items()}
        )
        inst.metric_actions = defaultdict(
            Counter, {k: Counter(v) for k, v in data.get("metric_actions", {}).items()}
        )
        inst.total_definitions_mined = data.get("total_definitions_mined", 0)
        inst.total_registers_mined = data.get("total_registers_mined", 0)
        return inst


DEFAULT_DATASET_PATH = Path(__file__).resolve().parent.parent / "dataset_knowledge.json"
DEFAULT_EQUIPEMENTIERS_DIR = os.environ.get(
    "EQUIPEMENTIERS_DIR",
    r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers",
)


def load_dataset_knowledge(path: str | Path | None = None) -> DatasetKnowledge | None:
    """Load a pre-trained DatasetKnowledge instance from JSON if available."""
    json_path = Path(path) if path else DEFAULT_DATASET_PATH
    if json_path.is_file():
        try:
            with open(json_path, encoding="utf-8") as f:
                data = json.load(f)
            return DatasetKnowledge.from_dict(data)
        except Exception:
            return None
    return None
