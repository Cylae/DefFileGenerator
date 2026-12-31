"""Build read-only trial profiles documented in docs/model_search.md and docs/pqi.md."""

import argparse
import csv
from pathlib import Path
from tempfile import TemporaryDirectory

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini


def main(out: Path | None = None) -> None:
    out = out or Path(__file__).resolve().parents[1] / "generated_definitions" / "candidates"
    out.parent.mkdir(exist_ok=True, parents=True)
    # A bad workbook or converter must not leave a mix of old and new profiles.
    with TemporaryDirectory(dir=out.parent) as temp:
        stage = Path(temp)
        _generate(stage)
        profiles = {p.name for p in stage.glob("*.csv")}
        expected = profiles | {Path(name).with_suffix(".ini").name for name in profiles}
        if len(profiles) != 14 or expected != {p.name for p in stage.iterdir()}:
            raise ValueError("Incomplete trial profile set")
        if not out.exists():
            stage.replace(out)
            return
        stale = [
            p
            for p in out.rglob("*")
            if p.suffix.lower() in {".csv", ".ini"} and (p.parent != out or p.name not in expected)
        ]
        if stale:
            raise ValueError(f"Unrelated definitions in trial directory: {stale}")
        for path in stage.iterdir():
            path.replace(out / path.name)


def _generate(out: Path) -> None:
    for dtype, ad, order, coef in [("I16", [300, 301], "", "0.01"), ("F32_W", [25, 27], "", "1")]:
        model = "EE160_Metric_" + dtype.removesuffix("_W")
        p = out / f"SEN_EE_Elektronik_{model}_Generic.csv"
        cfg = CSVHeaderConfig(
            manufacturer="EE_Elektronik", model=model, protocol="Modbus", category="Sensor"
        )
        rows = [
            dict(
                Info1="3",
                Info2=str(a),
                Info3=dtype,
                Info4=order,
                Name=n,
                Tag=t,
                CoefA=coef,
                CoefB="0",
                Unit=u,
                Action="4",
            )
            for a, n, t, u in zip(
                ad,
                ["Temperature", "Relative humidity"],
                ["TEMP_AMB", "HUMIDITY"],
                ["degC", "%"],
                strict=True,
            )
        ]
        _write_profile(p, cfg, rows)
    for model, points in {
        "EE650_Metric_I16": [
            (4001, "Temperature", "degC", "0.01", "TEMP_AMB"),
            (4020, "Air velocity", "m/s", "0.01", ""),
        ],
        "EE872_CO2_I16": [(4030, "Average CO2", "ppm", "1", ""), (4031, "Raw CO2", "ppm", "1", "")],
        "EE872_M13_Unheated_Metric_I16": [
            (4001, "Temperature", "degC", "0.01", "TEMP_AMB"),
            (4010, "Relative humidity", "%", "0.01", "HUMIDITY"),
            (4030, "Average CO2", "ppm", "1", ""),
            (4031, "Raw CO2", "ppm", "1", ""),
            (4052, "Dew point temperature", "degC", "0.01", ""),
            (4100, "Pressure", "mbar", "0.1", ""),
        ],
    }.items():
        p = out / f"SEN_EE_Elektronik_{model}_Generic.csv"
        cfg = CSVHeaderConfig(
            manufacturer="EE_Elektronik", model=model, protocol="Modbus", category="Sensor"
        )
        rows = [
            dict(
                Info1="3",
                Info2=str(a),
                Info3="I16",
                Info4="",
                Name=n,
                Tag=t,
                CoefA=c,
                CoefB="0",
                Unit=u,
                Action="4",
            )
            for a, n, u, c, t in points
        ]
        _write_profile(p, cfg, rows)

    # Half-cycle measurements, physical page 3 of both PQI maps. Exclude timestamp and ambiguous angle.
    names = "F UL1N UL2N UL3N UNE U12 U23 U31 IL1 IL2 IL3 IN P_L1 Q_L1 P_L2 Q_L2 P_L3 Q_L3 P_ges Qv_ges".split()
    units = ["Hz"] + ["V"] * 7 + ["A"] * 4 + ["W", "var"] * 4
    for device in ("PQI-DA-smart", "PQI-DE"):
        for dtype, order in (("F32_W", "LowWordFirst"), ("F32", "HighWordFirst")):
            model = device + "_" + order
            p = out / f"MET_AEberle_{model}_Generic.csv"
            cfg = CSVHeaderConfig(
                manufacturer="AEberle", model=model, protocol="Modbus", category="Meter"
            )
            rows = [
                dict(
                    Info1="3",
                    Info2=str(i),
                    Info3=dtype,
                    Info4="",
                    Name=n,
                    Tag="",
                    CoefA="1",
                    CoefB="0",
                    Unit=u,
                    Action="4",
                )
                for i, n, u in zip(range(102, 142, 2), names, units, strict=True)
            ]
            _write_profile(p, cfg, rows)

    # COMET specifies one-based register labels and gives the actual wire offsets.
    for family in (
        "T0310 T0410 T5410",
        "T3311 T3313 T3411 T7310 T7410",
        "T3319 T3319P T3419 T3419P T7311 T7411",
    ):
        model = family.replace(" ", "_") + "_Celsius"
        p = out / f"SEN_Comet_{model}_Generic.csv"
        cfg = CSVHeaderConfig(
            manufacturer="Comet", model=model, protocol="Modbus", category="Sensor"
        )
        rows = [
            dict(
                Info1="3",
                Info2="48",
                Info3="I16",
                Info4="",
                Name="Temperature",
                Tag="TEMP_AMB",
                CoefA="0.1",
                CoefB="0",
                Unit="degC",
                Action="4",
            )
        ]
        if not family.startswith("T03"):
            rows.append(
                dict(rows[0], Info2="49", Name="Relative humidity", Tag="HUMIDITY", Unit="%")
            )
        _write_profile(p, cfg, rows)

    p = out / "SEN_ApogeeInstruments_SI-5HR_Generic.csv"
    cfg = CSVHeaderConfig(
        manufacturer="ApogeeInstruments", model="SI-5HR", protocol="Modbus", category="Sensor"
    )
    rows = [
        dict(
            Info1="3",
            Info2=str(i * 2),
            Info3="F32",
            Info4="",
            Name=name,
            Tag="",
            CoefA="1",
            CoefB="0",
            Unit=unit,
            Action="4",
        )
        for i, (name, unit) in enumerate(
            [
                ("Target temperature", ""),
                ("Sensor temperature", ""),
                ("Detector millivolts", "mV"),
                ("Thermistor millivolts", "mV"),
            ]
        )
    ]
    _write_profile(p, cfg, rows)

    build_lc300(out)


def build_lc300(out: Path) -> None:
    """LC300 V8 protocol summary specifies register N at wire address N-1."""
    from openpyxl import load_workbook

    book = (
        Path(__file__).resolve().parents[1]
        / "sources/Sungrow/TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx"
    )
    workbook = load_workbook(book, read_only=True, data_only=True)
    try:
        table = list(workbook["Master Info-3x"].values)[3:50]
    finally:
        workbook.close()
    types = {"U16": "U16", "U32": "U32_W", "S32": "I32_W"}
    rows = []
    next_address = 10000
    for address, record in zip(range(10000, 10047), table, strict=True):
        fc, number, name, _, kind, gain, unit = record[1:8]
        if fc != "0x04" or number != address:
            raise ValueError(f"Unexpected LC300 address {record}")
        if address < next_address:
            if any(value is not None for value in (name, kind, gain, unit)):
                raise ValueError(f"Overlapping LC300 field at {address}")
            continue
        if not name or kind not in types or not gain:
            raise ValueError(f"Missing LC300 field at {address}")
        next_address += 1 if kind == "U16" else 2
        rows.append(
            dict(
                Info1="4",
                Info2=str(address - 1),
                Info3=types[kind],
                Info4="",
                Name=name.strip(),
                Tag="",
                CoefA=str(gain),
                CoefB="0",
                Unit="" if unit == "/" else unit,
                Action="4",
            )
        )
    if next_address != 10047 or len(rows) != 29:
        raise ValueError("Incomplete LC300 master table")
    p = out / "COM_Sungrow_LC300_Master_V8_Generic.csv"
    cfg = CSVHeaderConfig(
        manufacturer="Sungrow", model="LC300 Master V8", protocol="Modbus", category="Logger"
    )
    _write_profile(p, cfg, rows)


def _write_profile(p: Path, cfg: CSVHeaderConfig, rows: list[dict[str, str]]) -> None:
    if not Generator().write_output_csv(p, rows, config=cfg, validation_strict=True):
        raise ValueError(p)
    with p.open(encoding="utf-8", newline="") as stream:
        header, *data = csv.reader(stream, delimiter=";")
    fields = ("Info1", "Info2", "Info3", "Info4", "Name", "Tag", "CoefA", "CoefB", "Unit", "Action")
    expected = [[str(i), *(r[key] for key in fields)] for i, r in enumerate(rows, 1)]
    if (
        header != ["Modbus", cfg.category, cfg.manufacturer, cfg.model, *([""] * 7)]
        or data != expected
    ):
        raise ValueError(f"SunPM profile differs from source: {p.name}")
    check(p)


def check(p: Path) -> None:
    ini = p.with_suffix(".ini")
    ok, omissions = convert_sunpm_csv_to_webdynsun_ini(p, ini)
    if (
        not ok
        or omissions
        or not verify_webdynsun_ini(ini)[0]
        or not Generator().validate_csv(str(p), strict=True)
    ):
        raise ValueError((p, omissions))
    # Independently reconstruct each physical reading, including word order and signedness.
    types = {"I16": "3", "U16": "3", "I32_W": "6", "U32_W": "6", "F32": "7", "F32_W": "8"}
    requests = {}
    actual = []
    for line in ini.read_text(encoding="utf-8").splitlines():
        if not line[:1].isdigit():
            continue
        row = line.split(";")
        if len(row) == 10:
            if row[3] != "0" or row[6:8] != ["1", "2"]:
                raise ValueError(f"Inactive or writable request in {ini.name}")
            requests[row[0]] = row[2], int(row[4])
        else:
            fc, base = requests[row[1]]
            actual.append((fc, base + int(row[5]) - 1, row[2], row[3], row[4], *row[8:]))
    expected = []
    with p.open(encoding="utf-8", newline="") as stream:
        reader = csv.reader(stream, delimiter=";")
        next(reader)
        for row in reader:
            if row[10] != "4" or row[1] not in {"3", "4"}:
                raise ValueError(f"Inactive or writable measurement in {p.name}")
            signed = "2" if row[3].startswith("U") else "1"
            expected.append((row[1], int(row[2]), row[5], types[row[3]], signed, *row[7:]))
    if sorted(actual) != sorted(expected):
        raise ValueError(f"Classic profile differs from SunPM: {ini.name}")
    print(p.name)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, help="Directory for generated CSV/INI pairs")
    main(parser.parse_args().out)
