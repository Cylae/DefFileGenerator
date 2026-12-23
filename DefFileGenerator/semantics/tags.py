"""SunPM canonical tag definitions, legacy normalization, and DatasetKnowledge container."""

from __future__ import annotations

import json
import re
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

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
    "E_IMP",
    "ES",
    "EQ",
    "P_RATED",
    "Q_RATED",
    "U_DC",
    "I_DC",
    "P_DC",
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
    if tag in (
        "U_AC_L1",
        "U_AC_L2",
        "U_AC_L3",
        "I_AC_L1",
        "I_AC_L2",
        "I_AC_L3",
        "P_AC_L1",
        "P_AC_L2",
        "P_AC_L3",
    ):
        return True
    if tag.startswith("ALARM_") and tag[6:].isdigit():
        return True
    if tag.startswith("STATE_") and tag[6:].isdigit():
        return True
    if any(
        tag.startswith(pref)
        for pref in (
            "U_DC_MPPT_",
            "I_DC_MPPT_",
            "P_DC_MPPT_",
            "U_DC_STRING_",
            "I_DC_STRING_",
        )
    ):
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
            r"^(?:daily\s+)?(?:ac\s+)?(?:discharging\s+)?energy\s+(?:yield|of\s+current\s+day|today|daily)?$|"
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


def clean_variable_key(name: str) -> str:
    """Normalize variable name into a clean alphanumeric lookup token."""
    if not name:
        return ""
    n = name.strip().lower()
    n = unicodedata.normalize("NFKD", n)
    n = "".join(c for c in n if not unicodedata.combining(c))
    n = re.sub(r"^[0-9]+#\s*", "", n)
    n = re.sub(r"^[a-z0-9_-]+\s*-\s*", "", n)
    n = re.sub(r"^(?:inverter|onduleur|inv|wechselrichter|nibianqi)[\s_]+", "", n)
    n = re.sub(r"[\(\[\{][^\)\]\}]*[\)\]\}]", "", n)
    n = n.replace("_", " ")
    n = re.sub(r"[^\w\s]", " ", n)
    n = re.sub(r"\s+", " ", n).strip()
    return n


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
DEFAULT_EQUIPEMENTIERS_DIR = r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers"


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
