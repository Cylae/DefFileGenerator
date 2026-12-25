"""Golden Precision / Recall / Macro-F1 semantic benchmark across all 6 equipment families."""

from __future__ import annotations

import math
from dataclasses import dataclass

from DefFileGenerator.semantics import TagAttribution, infer_sunpm_tag, infer_sunpm_tag_explained


@dataclass(frozen=True)
class BenchmarkCase:
    """Single labelled test case for the golden semantic benchmark."""

    family: str
    name: str
    expected_tag: str
    unit: str = ""
    dtype: str = "U16"
    fc: str = "3"
    action: str = "4"


GOLDEN_BENCHMARK_CASES: tuple[BenchmarkCase, ...] = (
    # ------------------------------------------------------------------
    # 1. Inverter (EN / FR / DE / ES / IT / CN-EN + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Inverter", "Total Active Power", "P_AC", unit="W", dtype="I32", fc="4"),
    BenchmarkCase("Inverter", "Puissance active phase L1", "P_AC_1", unit="W", dtype="I32"),
    BenchmarkCase("Inverter", "Potencia activa fase 2", "P_AC_2", unit="W", dtype="I32"),
    BenchmarkCase("Inverter", "Potenza attiva fase 3", "P_AC_3", unit="W", dtype="I32"),
    BenchmarkCase("Inverter", "Wirkleistung", "P_AC", unit="kW", dtype="I32"),
    BenchmarkCase("Inverter", "逆变器有功功率", "P_AC", unit="W", dtype="I32"),
    BenchmarkCase("Inverter", "MPPT 1 Voltage", "U_DC_MPPT_1", unit="V", dtype="U16"),
    BenchmarkCase("Inverter", "MPPT 2 Current", "I_DC_MPPT_2", unit="A", dtype="U16"),
    BenchmarkCase("Inverter", "Nominal Power", "P_RATED", unit="kW", dtype="U32"),
    BenchmarkCase("Inverter", "Insulation Resistance", "R_ISO", unit="kOhm", dtype="U16"),
    BenchmarkCase("Inverter", "Température intérieure", "TEMP_INT", unit="°C", dtype="I16"),
    BenchmarkCase("Inverter", "Start Inverter", "CMD_ON", unit="", dtype="U16", fc="3", action="1"),
    BenchmarkCase(
        "Inverter",
        "Active Power Limitation (%)",
        "CMD_P_AC_SET_PERCENT",
        unit="%",
        fc="3",
        action="1",
    ),
    BenchmarkCase(
        "Inverter",
        "Active Power Limitation Absolute",
        "CMD_P_AC_SET_ABS",
        unit="W",
        fc="3",
        action="1",
    ),
    BenchmarkCase(
        "Inverter",
        "Active power limit",
        "CMD_P_AC_SET_ABS",
        unit="kW",
        fc="3",
        action="1",
    ),
    BenchmarkCase(
        "Inverter", "LiquidCooling1 Ambient Temperature", "TEMP_AMB", unit="°C", dtype="I16"
    ),
    BenchmarkCase("Inverter", "W_SF", "", unit="", dtype="I16"),
    BenchmarkCase(
        "Inverter", "Total Energy", "", unit="kW", dtype="U32"
    ),  # metrology trap: E_TOT in kW
    BenchmarkCase(
        "Inverter", "Active Power", "", unit="kWh", dtype="U32"
    ),  # metrology trap: P_AC in kWh
    BenchmarkCase(
        "Inverter", "Start Inverter", "", unit="", dtype="U16", fc="4", action="1"
    ),  # read-only FC
    BenchmarkCase(
        "Inverter", "Total Active Power", "", unit="W", dtype="STR16"
    ),  # non-numeric trap
    # ------------------------------------------------------------------
    # 2. Meter (EN / FR / DE / ES / IT / CN-EN + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Meter", "Phase A Voltage", "U_AC_1", unit="V", dtype="U16", fc="4"),
    BenchmarkCase("Meter", "Tension de réseau entre phase L1 et L2", "U_AC_L1L2", unit="V"),
    BenchmarkCase("Meter", "Tensione fase 2", "U_AC_2", unit="V"),
    BenchmarkCase("Meter", "Tensión fase 3", "U_AC_3", unit="V"),
    BenchmarkCase("Meter", "Phase A Current", "I_AC_1", unit="A"),
    BenchmarkCase("Meter", "Grid Frequency", "FREQ", unit="Hz"),
    BenchmarkCase("Meter", "Grid Voltage Frequency", "FREQ", unit="Hz"),
    BenchmarkCase("Meter", "Frecuencia de red", "FREQ", unit="Hz"),
    BenchmarkCase("Meter", "Frequenza di rete", "FREQ", unit="Hz"),
    BenchmarkCase("Meter", "电网频率", "FREQ", unit="Hz"),
    BenchmarkCase("Meter", "Total Power Factor", "PF", unit=""),
    BenchmarkCase("Meter", "Active Import Energy", "E_IMP", unit="kWh", dtype="U32"),
    BenchmarkCase("Meter", "Active Export Energy", "E_EXP", unit="kWh", dtype="U32"),
    BenchmarkCase("Meter", "Energía diaria", "E_DAY", unit="kWh", dtype="U32"),
    BenchmarkCase("Meter", "Total Reactive Power", "Q_AC", unit="kvar", dtype="I32"),
    BenchmarkCase("Meter", "Total Apparent Power", "S_AC", unit="kVA", dtype="U32"),
    BenchmarkCase("Meter", "THD tension Phase L1", "", unit="%"),
    BenchmarkCase("Meter", "Grid Frequency", "", unit="V"),  # metrology trap: FREQ in V
    BenchmarkCase("Meter", "CosPhi Excitation Type", "", unit=""),  # metrology trap: PF mode enum
    BenchmarkCase("Meter", "Phase A Voltage", "", unit="A"),  # metrology trap: U_AC_1 in A
    BenchmarkCase("Meter", "Phase A Current", "", unit="V"),  # metrology trap: I_AC_1 in V
    # ------------------------------------------------------------------
    # 3. Sensor (EN / FR / DE / ES / IT / CN-EN + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Sensor", "Plane of Array Irradiance", "POA", unit="W/m²"),
    BenchmarkCase("Sensor", "Global Horizontal Irradiance", "GHI", unit="W/m²"),
    BenchmarkCase("Sensor", "Irradiancia horizontal global", "GHI", unit="W/m2"),
    BenchmarkCase("Sensor", "Ambient Temperature", "TEMP_AMB", unit="°C", dtype="I16"),
    BenchmarkCase("Sensor", "Temperatura ambiente", "TEMP_AMB", unit="°C", dtype="I16"),
    BenchmarkCase("Sensor", "PV Cell Module Temperature", "TEMP_CELL", unit="°C", dtype="I16"),
    BenchmarkCase("Sensor", "Anemometer Wind Speed", "WIND_SPEED", unit="m/s"),
    BenchmarkCase("Sensor", "Velocidad del viento", "WIND_SPEED", unit="m/s"),
    BenchmarkCase("Sensor", "Wind Bearing Angle", "WIND_BEARING", unit="°"),
    BenchmarkCase("Sensor", "Relative Humidity", "HUMIDITY", unit="%"),
    BenchmarkCase("Sensor", "Barometric Pressure", "PRESSURE", unit="hPa"),
    BenchmarkCase("Sensor", "Daily Rainfall", "RAIN", unit="mm"),
    BenchmarkCase("Sensor", "Tracker Horizontal Angle", "", unit="deg"),
    BenchmarkCase("Sensor", "Ambient Temperature", "", unit="W", dtype="I16"),  # metrology trap
    BenchmarkCase(
        "Sensor", "Global Horizontal Irradiance", "", unit="W/m2", dtype="RAW"
    ),  # non-numeric
    # ------------------------------------------------------------------
    # 4. Battery (EN / FR / DE / ES / IT / CN-EN + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Battery", "Battery State of Charge", "SOC", unit="%"),
    BenchmarkCase("Battery", "Estado de carga bateria", "SOC", unit="%"),
    BenchmarkCase("Battery", "Stato di carica batteria", "SOC", unit="%"),
    BenchmarkCase("Battery", "电池剩余电量", "SOC", unit="%"),
    BenchmarkCase("Battery", "Battery State of Health", "SOH", unit="%"),
    BenchmarkCase("Battery", "Battery Temperature", "TEMP", unit="°C", dtype="I16"),
    BenchmarkCase("Battery", "Max Cell Voltage", "U_CELL_MAX", unit="V"),
    BenchmarkCase("Battery", "Min Cell Voltage", "U_CELL_MIN", unit="V"),
    BenchmarkCase("Battery", "Battery Max Temperature", "TEMP_MAX", unit="°C", dtype="I16"),
    BenchmarkCase("Battery", "Battery Min Temperature", "TEMP_MIN", unit="°C", dtype="I16"),
    BenchmarkCase("Battery", "DC Bus Voltage", "U_DC", unit="V"),
    BenchmarkCase("Battery", "Battery State of Charge", "", unit="V"),  # metrology trap
    BenchmarkCase("Battery", "DC Bus Voltage", "", unit="V", dtype="IP"),  # non-numeric trap
    # ------------------------------------------------------------------
    # 5. Logger (EN / FR / DE / ES / IT / CN-EN + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Logger", "Serial Number", "SERIAL", unit="", dtype="STRING"),
    BenchmarkCase("Logger", "Device Model", "MODEL", unit="", dtype="STRING"),
    BenchmarkCase("Logger", "Manufacturer", "MANUFACTURER", unit="", dtype="STRING"),
    BenchmarkCase("Logger", "Modbus Slave Address", "UNIT_ID", unit=""),
    BenchmarkCase("Logger", "Commit Parameters Command", "CMD_COMMIT", unit="", fc="3", action="1"),
    BenchmarkCase("Logger", "Total Active Power", "P_AC", unit="kW", dtype="F32"),
    BenchmarkCase("Logger", "Cumulative Total Energy", "E_TOT", unit="kWh", dtype="U32"),
    BenchmarkCase("Logger", "Git Commit Hash", "", unit="", dtype="STRING"),
    BenchmarkCase(
        "Logger", "Commit Parameters Command", "", unit="", fc="3", action="4"
    ),  # Action=4 trap
    # ------------------------------------------------------------------
    # 6. Other (EVSE / HVAC / Drives / Display + hostile traps)
    # ------------------------------------------------------------------
    BenchmarkCase("Other", "Charging State", "STATE", unit=""),
    BenchmarkCase("Other", "EVSE Error Code", "FAULT_CODE", unit=""),
    BenchmarkCase("Other", "Charging Current Phase L1", "I_AC_1", unit="A"),
    BenchmarkCase("Other", "Current Session Charged Energy", "E_DAY", unit="kWh"),
    BenchmarkCase("Other", "Outdoor temperature", "TEMP_AMB", unit="°C", dtype="I16"),
    BenchmarkCase("Other", "Relative Humidity", "HUMIDITY", unit="%"),
    BenchmarkCase("Other", "DC Link Voltage", "U_DC", unit="V"),
    BenchmarkCase("Other", "Heatsink Temperature", "TEMP_INT", unit="°C", dtype="I16"),
    BenchmarkCase("Other", "Display Avoided CO2", "AVOIDED_CO2", unit="kg"),
    BenchmarkCase("Other", "Set Charging Current Limit", "", unit="A"),
    BenchmarkCase("Other", "Supply temperature", "", unit="°C"),
    BenchmarkCase("Other", "Requested compressor frequency", "", unit="Hz"),
    BenchmarkCase("Other", "AO value channel 0", "", unit=""),
    BenchmarkCase("Other", "TotalPowerDrained", "", unit="W"),
    BenchmarkCase("Other", "DC Link Voltage", "", unit="V", dtype="MAC"),  # non-numeric trap
)


def _compute_metrics(cases: tuple[BenchmarkCase, ...]) -> dict[str, dict[str, float]]:
    """Compute Precision, Recall, and Macro-F1 per family and overall."""
    by_family: dict[str, dict[str, int]] = {}
    for case in cases:
        bucket = by_family.setdefault(case.family, {"tp": 0, "fp": 0, "fn": 0})
        attr = infer_sunpm_tag_explained(
            case.name,
            equipment_type=case.family,
            use_learned_dataset=False,
            unit=case.unit,
            dtype=case.dtype,
            fc=case.fc,
            action=case.action,
        )
        pred = attr.tag
        expected = case.expected_tag
        if expected:
            if pred == expected:
                bucket["tp"] += 1
            elif pred:
                bucket["fp"] += 1
                bucket["fn"] += 1
            else:
                bucket["fn"] += 1
        elif pred:
            bucket["fp"] += 1

    results: dict[str, dict[str, float]] = {}
    for family, counts in by_family.items():
        tp, fp, fn = counts["tp"], counts["fp"], counts["fn"]
        prec = tp / (tp + fp) if (tp + fp) else 1.0
        rec = tp / (tp + fn) if (tp + fn) else 1.0
        f1 = (2 * prec * rec / (prec + rec)) if (prec + rec) else 0.0
        results[family] = {"precision": prec, "recall": rec, "f1": f1}

    macro_f1 = sum(m["f1"] for m in results.values()) / len(results)
    macro_prec = sum(m["precision"] for m in results.values()) / len(results)
    macro_rec = sum(m["recall"] for m in results.values()) / len(results)
    results["OVERALL"] = {
        "precision": macro_prec,
        "recall": macro_rec,
        "f1": macro_f1,
    }
    return results


def test_semantics_benchmark_all_six_families_and_explainability() -> None:
    """Verify Precision/Recall/Macro-F1 >= 0.95 across all 6 equipment families and zero trap leaks."""
    families_seen = {c.family for c in GOLDEN_BENCHMARK_CASES}
    assert families_seen == {"Inverter", "Meter", "Sensor", "Battery", "Logger", "Other"}

    for case in GOLDEN_BENCHMARK_CASES:
        attr = infer_sunpm_tag_explained(
            case.name,
            equipment_type=case.family,
            use_learned_dataset=False,
            unit=case.unit,
            dtype=case.dtype,
            fc=case.fc,
            action=case.action,
        )
        assert isinstance(attr, TagAttribution)
        assert math.isfinite(attr.confidence)
        assert 0.0 <= attr.confidence <= 1.0
        if attr.tag == "":
            assert attr.confidence == 0.0
        else:
            assert attr.confidence > 0.0
            assert attr.evidence.strip()
            assert attr.source_rule.strip()
        assert attr.as_tuple() == (attr.tag, attr.confidence, attr.evidence)
        assert attr.tag == infer_sunpm_tag(
            case.name,
            equipment_type=case.family,
            use_learned_dataset=False,
            unit=case.unit,
            dtype=case.dtype,
            fc=case.fc,
            action=case.action,
        )
        assert attr.tag == case.expected_tag, (
            f"[{case.family}] {case.name!r} (unit={case.unit!r}, dtype={case.dtype!r}, "
            f"fc={case.fc!r}, action={case.action!r}): expected {case.expected_tag!r}, "
            f"got {attr.tag!r} ({attr.evidence})"
        )

    metrics = _compute_metrics(GOLDEN_BENCHMARK_CASES)
    for family, m in metrics.items():
        assert m["precision"] >= 0.95, f"{family} precision too low: {m}"
        assert m["recall"] >= 0.95, f"{family} recall too low: {m}"
        assert m["f1"] >= 0.95, f"{family} F1 too low: {m}"


def test_semantics_benchmark_with_learned_knowledge_and_pinyin() -> None:
    """Verify live DatasetKnowledge and CN Pinyin terms preserve Macro-F1 >= 0.95 and trap safety."""
    for case in GOLDEN_BENCHMARK_CASES:
        attr = infer_sunpm_tag_explained(
            case.name,
            equipment_type=case.family,
            use_learned_dataset=True,
            unit=case.unit,
            dtype=case.dtype,
            fc=case.fc,
            action=case.action,
        )
        assert attr.tag == case.expected_tag, (
            f"[learned:{case.family}] {case.name!r}: expected {case.expected_tag!r}, "
            f"got {attr.tag!r} ({attr.evidence})"
        )

    pinyin_cases = [
        ("yougong gonglv", "Inverter", "P_AC"),
        ("wugong gonglv", "Inverter", "Q_AC"),
        ("dianwang pinlv", "Meter", "FREQ"),
        ("gonglv yinshu", "Meter", "PF"),
        ("zong fadianliang", "Inverter", "E_TOT"),
        ("rifadianliang", "Inverter", "E_DAY"),
        ("shengyu dianliang", "Battery", "SOC"),
        ("huanjing wendu", "Sensor", "TEMP_AMB"),
    ]
    for label, fam, expected in pinyin_cases:
        attr = infer_sunpm_tag_explained(label, equipment_type=fam)
        assert attr.tag == expected, f"Pinyin {label!r}: expected {expected!r}, got {attr.tag!r}"
        assert 0.0 < attr.confidence <= 1.0
