"""Strict metrological physics validation for SunPM tags, units, types, and Modbus FCs."""

from __future__ import annotations

import re
from dataclasses import dataclass

from .tags import is_canonical_sunpm_tag, normalize_multilingual_text

_ENERGY_ACTIVE_UNITS: frozenset[str] = frozenset({"wh", "mwh_milli", "kwh", "mwh", "gwh"})
_ENERGY_REACTIVE_UNITS: frozenset[str] = frozenset({"varh", "mvarh_milli", "kvarh", "mvarh"})
_ENERGY_APPARENT_UNITS: frozenset[str] = frozenset({"vah", "mvah_milli", "kvah", "mvah"})
_POWER_ACTIVE_UNITS: frozenset[str] = frozenset({"w", "mw_milli", "kw", "mw", "gw"})
_POWER_REACTIVE_UNITS: frozenset[str] = frozenset({"var", "mvar_milli", "kvar", "mvar"})
_POWER_APPARENT_UNITS: frozenset[str] = frozenset({"va", "mva_milli", "kva", "mva"})
_VOLTAGE_UNITS: frozenset[str] = frozenset({"v", "mv", "uv", "cv", "kv", "mv_mega"})
_CURRENT_UNITS: frozenset[str] = frozenset({"a", "ma", "ca", "ua", "ka"})
_FREQUENCY_UNITS: frozenset[str] = frozenset({"hz", "mhz_milli", "khz", "mhz_mega"})
_TEMPERATURE_UNITS: frozenset[str] = frozenset({"degc", "c", "degf", "f", "k"})
_IRRADIANCE_UNITS: frozenset[str] = frozenset({"w/m2", "kw/m2"})
_RESISTANCE_UNITS: frozenset[str] = frozenset({"ohm", "mohm_milli", "uohm", "kohm", "mohm_mega"})
_TIME_UNITS: frozenset[str] = frozenset(
    {
        "s",
        "sec",
        "secs",
        "second",
        "seconds",
        "ms",
        "msec",
        "min",
        "mins",
        "h",
        "hr",
        "hrs",
        "hour",
        "hours",
    }
)
_SPEED_UNITS: frozenset[str] = frozenset({"m/s", "km/h", "mph"})
_ANGLE_UNITS: frozenset[str] = frozenset({"deg", "rad", "°"})
_PRESSURE_UNITS: frozenset[str] = frozenset({"pa", "hpa", "kpa", "bar", "mbar"})
_RATIO_UNITS: frozenset[str] = frozenset({"%", "%rh", "rh", "pct", "percent"})
_PF_ALLOWED_UNITS: frozenset[str] = frozenset(
    {
        "",
        "cos(phi)",
        "cosphi",
        "cos()",
        "cos_phi",
        "cos phi",
        "cos",
        "pf",
        "%",
        "pct",
        "percent",
        "pu",
        "p.u.",
        "p.u",
        "1",
        "-",
        "0.01",
        "0.001",
        "1/100 signed",
        "4q_fp_pf",
        "u",
    }
)

_NON_NUMERIC_TYPES: frozenset[str] = frozenset(
    {"STRING", "STRING_W", "STRING_B", "STRING_WB", "RAW", "IP", "IPV6", "MAC"}
)
_TEXT_ALLOWED_TAGS: frozenset[str] = frozenset({"SERIAL", "MODEL", "MANUFACTURER"})
_SCALAR_PHYSICAL_PREFIXES: tuple[str, ...] = (
    "P_AC",
    "Q_AC",
    "S_AC",
    "U_AC",
    "U_LE_AC",
    "U_NE",
    "I_AC",
    "FREQ",
    "PF",
    "E_TOT",
    "E_DAY",
    "E_EXP",
    "E_IMP",
    "ES",
    "EQ",
    "P_RATED",
    "Q_RATED",
    "U_DC",
    "I_DC",
    "P_DC",
    "U_CELL",
    "TEMP",
    "R_ISO",
    "TOT",
    "POA",
    "GHI",
    "WIND_",
    "HUMIDITY",
    "PRESSURE",
    "RAIN",
    "SOC",
    "SOH",
    "AVOIDED_CO2",
    "SELF_CONSUMPTION_RATIO",
    "LOAD_P_AC",
    "UNIT_ID",
    "CMD_",
)

_PF_INVALID_NAME_TERMS: tuple[str, ...] = (
    "type",
    "excitation",
    "mode",
    "timeout",
    "filtre",
    "filter",
    "taux",
    "retombee",
    "declenchement",
    "nominal",
    "sensibilite",
    "sensitivity",
    "enum",
    "direction",
    "sign",
    "setting",
    "consigne",
    "setpoint",
)


@dataclass(frozen=True)
class MetrologyValidationResult:
    """Result of checking a SunPM tag against unit, type, FC, action, and label physics."""

    is_valid: bool
    code: str = ""
    field: str = ""
    message: str = ""
    suggestion: str = ""


def normalize_unit_token(unit: str | None) -> str:
    """Normalize an engineering unit string while preserving milli vs Mega prefix case."""
    if unit is None:
        return ""
    clean = unit.strip().lstrip("'").strip()
    if not clean or clean in {"?", "-", "--", "none", "n/a", "na"}:
        return ""
    # Strip optional leading scale multiplier like '0.1V', '0.01Hz', '0.1℃', '0.1 deg cel'
    # Guard against '4Q_FP_PF' by requiring decimal/10^n multiplier or whitespace separation.
    m_scaled = re.match(
        r"^(?:[+-]?(?:0\.\d+|10+)\s*|[+-]?(?:\d+(?:\.\d+)?|\.\d+)\s+)([A-Za-z%\u00b0\u00ba\u00b5\u03bc\u2103\u2109\u03a9\u03c9].*)$",
        clean,
    )
    if m_scaled:
        clean = m_scaled.group(1).strip()
    # Strip trailing '/10', '/100', '/1000' scale markers like 'Hz/10' (preserving 'm/s', 'W/m2')
    m_div_scale = re.match(r"^(.+?)\s*/\s*(?:10|100|1000)$", clean)
    if m_div_scale:
        clean = m_div_scale.group(1).strip()
    if clean in ("mW", "mWh", "mV", "mA", "mVA", "mHz", "mvar", "mvarh", "mOhm", "mohm"):
        return {
            "mW": "mw_milli",
            "mWh": "mwh_milli",
            "mV": "mv",
            "mA": "ma",
            "mVA": "mva_milli",
            "mHz": "mhz_milli",
            "mvar": "mvar_milli",
            "mvarh": "mvarh_milli",
            "mOhm": "mohm_milli",
            "mohm": "mohm_milli",
        }[clean]
    if clean in ("MW", "MWh", "MV", "MA", "MVA", "MHz", "Mvar", "Mvarh", "MOhm"):
        return {
            "MW": "mw",
            "MWh": "mwh",
            "MV": "mv_mega",
            "MA": "ma_mega",
            "MVA": "mva",
            "MHz": "mhz_mega",
            "Mvar": "mvar",
            "Mvarh": "mvarh",
            "MOhm": "mohm_mega",
        }[clean]
    low = re.sub(r"\s+", " ", clean.lower())
    low = re.sub(
        r"\b(?:degr?|deg)\s*\.?\s*(?:celsius|celcius|cel|c)\b",
        "degc",
        low,
    )
    low = (
        low.replace("\u2103", "degc")
        .replace("\u2109", "degf")
        .replace("\u00bac", "degc")
        .replace("\u00ba c", "degc")
        .replace("\u00baf", "degf")
        .replace("\u00ba f", "degf")
        .replace("\u00b5", "u")
        .replace("\u03bc", "u")
        .replace("\u00b0c / \u00b0f", "degc")
        .replace("\u00b0c/\u00b0f", "degc")
        .replace("\u00b0c", "degc")
        .replace("\u00b0 c", "degc")
        .replace("celsius", "degc")
        .replace("celcius", "degc")
        .replace("\u00b0f", "degf")
        .replace("fahrenheit", "degf")
        .replace("\u03a9", "ohm")
        .replace("\u03c9", "ohm")
        .replace("w/m\u00b2", "w/m2")
        .replace("w/m^2", "w/m2")
        .replace("kw/m\u00b2", "kw/m2")
        .replace("kw/m^2", "kw/m2")
    )
    if low in {"v ac", "v dc", "vac", "vdc", "vrms", "volt", "volts"}:
        return "v"
    if low in {"a ac", "a dc", "aac", "adc", "arms", "irms", "amp", "amps", "ampere", "amperes"}:
        return "a"
    if low in {"watt", "watts"}:
        return "w"
    if low in {"hertz"}:
        return "hz"
    if low == "k\u03a9" or low == "kohm":
        return "kohm"
    if low in ("°", "deg", "degree", "degrees"):
        return "deg"
    return low


def classify_unit(unit: str | None) -> str:
    """Classify a normalized unit string into its physical dimension."""
    tok = normalize_unit_token(unit)
    if not tok:
        return ""
    if tok in _ENERGY_ACTIVE_UNITS:
        return "energy"
    if tok in _ENERGY_REACTIVE_UNITS:
        return "reactive_energy"
    if tok in _ENERGY_APPARENT_UNITS:
        return "apparent_energy"
    if tok in _POWER_ACTIVE_UNITS:
        return "active_power"
    if tok in _POWER_REACTIVE_UNITS:
        return "reactive_power"
    if tok in _POWER_APPARENT_UNITS:
        return "apparent_power"
    if tok in _VOLTAGE_UNITS:
        return "voltage"
    if tok in _CURRENT_UNITS:
        return "current"
    if tok in _FREQUENCY_UNITS:
        return "frequency"
    if tok in _TEMPERATURE_UNITS:
        return "temperature"
    if tok in _IRRADIANCE_UNITS:
        return "irradiance"
    if tok in _RESISTANCE_UNITS:
        return "resistance"
    if tok in _TIME_UNITS:
        return "time"
    if tok in _SPEED_UNITS:
        return "speed"
    if tok in _ANGLE_UNITS:
        return "angle"
    if tok in _PRESSURE_UNITS:
        return "pressure"
    if tok in _RATIO_UNITS:
        return "ratio"
    return "other"


def is_non_numeric_dtype(dtype: str | None) -> bool:
    """Return True if *dtype* represents a non-numeric string, byte blob, or network address."""
    if not dtype:
        return False
    dt = dtype.strip().upper()
    if not dt:
        return False
    if dt in _NON_NUMERIC_TYPES:
        return True
    return bool(re.fullmatch(r"STR\d+(?:_(?:W|B|WB))?", dt))


def is_scalar_physical_tag(tag: str | None) -> bool:
    """Return True if *tag* denotes a scalar physical telemetry/command quantity (non-text)."""
    if not tag:
        return False
    tu = tag.strip().upper()
    if not tu or tu in _TEXT_ALLOWED_TAGS:
        return False
    if tu.startswith(_SCALAR_PHYSICAL_PREFIXES):
        return True
    if re.fullmatch(r"[IUP]_DC_\d+", tu):
        return True
    return False


def _normalize_fc_token(fc: str | int | None) -> str:
    if fc is None or isinstance(fc, bool):
        return ""
    raw = str(fc).strip().lower()
    if not raw:
        return ""
    if raw in ("1", "01", "fc1", "fc01", "0x01", "coil", "coils", "5", "05", "fc5", "fc05", "15"):
        return "1"
    if raw in ("2", "02", "fc2", "fc02", "0x02", "discrete", "discrete input", "discrete inputs"):
        return "2"
    if raw in (
        "3",
        "03",
        "fc3",
        "fc03",
        "0x03",
        "holding",
        "holding register",
        "holding registers",
        "6",
        "06",
        "fc6",
        "fc06",
        "16",
        "fc16",
    ):
        return "3"
    if raw in ("4", "04", "fc4", "fc04", "0x04", "input", "input register", "input registers"):
        return "4"
    return raw


def validate_tag_metrology(
    tag: str | None,
    *,
    unit: str | None = "",
    dtype: str | None = "",
    fc: str | int | None = "",
    action: str | int | None = "",
    name: str | None = "",
) -> MetrologyValidationResult:
    """Validate a candidate or assigned SunPM tag against metrological physics invariants."""
    if isinstance(fc, bool):
        return MetrologyValidationResult(
            is_valid=False,
            code="INCOHERENT_ACTION",
            field="Info1",
            message=f"Invalid boolean Modbus function code {fc!r} (expected 1..4).",
        )
    if isinstance(action, bool):
        return MetrologyValidationResult(
            is_valid=False,
            code="INCOHERENT_ACTION",
            field="Action",
            message=f"Invalid boolean Webdyn Action {action!r} (expected integer code).",
        )

    tag_clean = tag.strip() if isinstance(tag, str) else ""
    if not tag_clean:
        return MetrologyValidationResult(is_valid=True)

    tu = tag_clean.upper()
    unit_clean = unit.strip() if isinstance(unit, str) else ""
    dtype_clean = dtype.strip() if isinstance(dtype, str) else ""
    name_clean = name.strip() if isinstance(name, str) else ""
    unit_tok = normalize_unit_token(unit_clean)
    unit_cls = classify_unit(unit_clean)
    fc_norm = _normalize_fc_token(fc)
    act_clean = str(action).strip() if action is not None else ""

    # 1. Scalar physical tags cannot sit on STRING/STR*/RAW/IP/IPV6/MAC
    if dtype_clean and is_non_numeric_dtype(dtype_clean) and is_scalar_physical_tag(tag_clean):
        return MetrologyValidationResult(
            is_valid=False,
            code="INCOHERENT_TYPE",
            field="Info3",
            message=(
                f"Scalar physical/command tag '{tag_clean}' cannot be assigned to non-numeric "
                f"data type '{dtype_clean}'."
            ),
        )

    # 2. Commands must not sit on read-only FCs (2, 4) or read-only Action=4
    if tu.startswith("CMD_"):
        if fc_norm in ("2", "4"):
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_ACTION",
                field="Info1",
                message=(
                    f"Remote command '{tag_clean}' cannot use read-only Modbus FC={fc_norm} "
                    "(requires writable FC 1 or 3)."
                ),
                suggestion="3",
            )
        if act_clean == "4":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_ACTION",
                field="Action",
                message=(
                    f"Remote command '{tag_clean}' has Action=4 (read-only telemetry) "
                    "instead of 1 (write)."
                ),
                suggestion="1",
            )
        if tu in {
            "CMD_P_AC_SET_PERCENT",
            "CMD_P_AC_LIM_PERCENT",
            "CMD_Q_AC_SET_PERCENT",
            "CMD_Q_AC_LIM_PERCENT",
            "CMD_Q_PERCENT",
        } and unit_cls in {"active_power", "reactive_power", "apparent_power"}:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Percentage command tag '{tag_clean}' has absolute power unit '{unit_clean}'."
                ),
            )
        if (
            tu
            in {
                "CMD_P_AC_SET_ABS",
                "CMD_P_AC_LIM_ABS",
                "CMD_Q_AC_SET_ABS",
                "CMD_Q_AC_LIM_ABS",
            }
            and unit_tok == "%"
        ):
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Absolute power command tag '{tag_clean}' has percentage unit '{unit_clean}'."
                ),
            )
        return MetrologyValidationResult(is_valid=True)

    # 3. Power Factor guard against excitation/mode enums & dimensional units
    if tu in {"PF", "PF_1", "PF_2", "PF_3"}:
        if name_clean:
            low_name = normalize_multilingual_text(name_clean)
            if any(bad in low_name for bad in _PF_INVALID_NAME_TERMS):
                return MetrologyValidationResult(
                    is_valid=False,
                    code="INCOHERENT_SEMANTICS",
                    field="Name",
                    message=(
                        f"Power factor tag '{tag_clean}' cannot be assigned to excitation/mode "
                        f"or setpoint register '{name_clean}'."
                    ),
                )
        if unit_tok and unit_tok not in _PF_ALLOWED_UNITS:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Power factor tag '{tag_clean}' has invalid unit '{unit_clean}'.",
            )
        return MetrologyValidationResult(is_valid=True)

    if not unit_tok:
        return MetrologyValidationResult(is_valid=True)

    # 4. Cumulative energy vs instantaneous power & physical dimension checks
    if tu in {
        "E_TOT",
        "E_TOT_1",
        "E_TOT_2",
        "E_TOT_3",
        "E_DAY",
        "E_EXP",
        "E_EXP_1",
        "E_EXP_2",
        "E_EXP_3",
        "E_IMP",
        "E_IMP_1",
        "E_IMP_2",
        "E_IMP_3",
    }:
        if unit_cls in {
            "active_power",
            "reactive_power",
            "apparent_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
            "speed",
            "pressure",
            "irradiance",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Energy tag '{tag_clean}' has non-energy unit '{unit_clean}' "
                    "(expected Wh/kWh/MWh)."
                ),
            )
    elif tu in {"ES", "ES_1", "ES_2", "ES_3", "ES_EXP", "ES_IMP"}:
        if unit_cls in {
            "active_power",
            "reactive_power",
            "apparent_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Apparent energy tag '{tag_clean}' has instantaneous/mismatched unit '{unit_clean}'."
                ),
            )
    elif tu in {"EQ", "EQ_1", "EQ_2", "EQ_3", "EQ_EXP", "EQ_IMP"}:
        if unit_cls in {
            "active_power",
            "reactive_power",
            "apparent_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Reactive energy tag '{tag_clean}' has instantaneous/mismatched unit '{unit_clean}'."
                ),
            )
    elif tu in {"P_RATED", "Q_RATED"}:
        if unit_cls in {
            "energy",
            "reactive_energy",
            "apparent_energy",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
            "speed",
            "pressure",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Rated power tag '{tag_clean}' has invalid unit '{unit_clean}' "
                    "(expected W/kW/VA/var)."
                ),
            )
    elif tu in {"P_AC", "P_AC_1", "P_AC_2", "P_AC_3", "P_DC", "LOAD_P_AC"} or tu.startswith(
        "P_DC_"
    ):
        if unit_cls in {
            "energy",
            "reactive_energy",
            "apparent_energy",
            "reactive_power",
            "apparent_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
            "speed",
            "pressure",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Active power tag '{tag_clean}' has invalid unit '{unit_clean}' "
                    "(expected W/kW/MW)."
                ),
            )
    elif tu in {"Q_AC", "Q_AC_1", "Q_AC_2", "Q_AC_3"}:
        if unit_cls in {
            "energy",
            "reactive_energy",
            "apparent_energy",
            "active_power",
            "apparent_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Reactive power tag '{tag_clean}' has invalid unit '{unit_clean}' "
                    "(expected var/kvar)."
                ),
            )
    elif tu in {"S_AC", "S_AC_1", "S_AC_2", "S_AC_3"}:
        if unit_cls in {
            "energy",
            "reactive_energy",
            "apparent_energy",
            "active_power",
            "reactive_power",
            "voltage",
            "current",
            "frequency",
            "temperature",
            "ratio",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Apparent power tag '{tag_clean}' has invalid unit '{unit_clean}' "
                    "(expected VA/kVA)."
                ),
            )
    elif tu in {"FREQ", "FREQ_1", "FREQ_2", "FREQ_3"}:
        if unit_cls != "frequency":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Frequency tag '{tag_clean}' has invalid unit '{unit_clean}' (expected Hz).",
            )
    elif tu.startswith(("U_AC", "U_LE_AC", "U_DC", "U_CELL")) or tu == "U_NE":
        if unit_cls != "voltage":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Voltage tag '{tag_clean}' has invalid unit '{unit_clean}' (expected V/kV).",
            )
    elif tu.startswith(("I_AC", "I_DC")):
        if unit_cls != "current":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Current tag '{tag_clean}' has invalid unit '{unit_clean}' (expected A/mA).",
            )
    elif tu in {"TEMP", "TEMP_INT", "TEMP_AMB", "TEMP_CELL", "TEMP_MAX", "TEMP_MIN"}:
        if unit_cls != "temperature":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=(
                    f"Temperature tag '{tag_clean}' has invalid unit '{unit_clean}' "
                    "(expected °C/degC/K)."
                ),
            )
    elif tu in {"POA", "GHI"}:
        if unit_cls not in {"irradiance", "other"} and unit_cls != "":
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Irradiance tag '{tag_clean}' has invalid unit '{unit_clean}' (expected W/m²).",
            )
    elif tu == "R_ISO":
        if unit_cls not in {"resistance", "other"}:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Insulation resistance tag '{tag_clean}' has invalid unit '{unit_clean}'.",
            )
    elif tu in {"SOC", "SOH", "HUMIDITY", "SELF_CONSUMPTION_RATIO"}:
        if unit_cls in {
            "voltage",
            "current",
            "active_power",
            "reactive_power",
            "apparent_power",
            "energy",
            "frequency",
            "temperature",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Percentage/ratio tag '{tag_clean}' has invalid unit '{unit_clean}'.",
            )
    elif tu in {"RAIN", "WIND_SPEED", "WIND_BEARING", "PRESSURE"}:
        if unit_cls in {
            "voltage",
            "current",
            "active_power",
            "reactive_power",
            "apparent_power",
            "energy",
            "frequency",
            "temperature",
        }:
            return MetrologyValidationResult(
                is_valid=False,
                code="INCOHERENT_UNIT",
                field="Unit",
                message=f"Meteorological tag '{tag_clean}' has invalid electrical/thermal unit '{unit_clean}'.",
            )

    if is_canonical_sunpm_tag(tag_clean):
        return MetrologyValidationResult(is_valid=True)
    return MetrologyValidationResult(is_valid=True)


__all__ = [
    "MetrologyValidationResult",
    "classify_unit",
    "is_non_numeric_dtype",
    "is_scalar_physical_tag",
    "normalize_unit_token",
    "validate_tag_metrology",
]
