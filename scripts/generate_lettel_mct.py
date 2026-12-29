"""Build FC03 Lettel MCT meter profiles against the pinned French register tables.

All four manuals show 43 68 99 9A at offset 0 as 232.6 V. The MCT1 Float
column lists precision, so only Int and Long receive the decimal coefficients.
Confirm MCT1 power and energy units and signed integer ranges on commissioning.
"""

import argparse
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

TABLES = Path(__file__).with_name("data") / "lettel_sources.json"
FAMILIES = ("MCT1-140", "MCT1-1100", "MCT2", "MCT4")
Row = dict[str, str]
ENERGY = ("Active import", "Active export", "Reactive import", "Reactive export")
POWER = ("Active power", "Reactive power", "Apparent power")


def _row(
    address: int, name: str, unit: str, dtype: str = "F32", gain: str = "1", tag: str = ""
) -> Row:
    return dict(
        Info1="3",
        Info2=str(address),
        Info3=dtype,
        Info4="",
        Name=name,
        Tag=tag,
        CoefA=gain,
        CoefB="0",
        Unit=unit,
        Action="4",
    )


def _instantaneous(family: str, phase_energy: bool) -> list[Row]:
    """Tables pp. 3–4. MCT4 phase energies require the corresponding display option."""
    three = family == "MCT4"
    kilo = "" if family.startswith("MCT1") else "k"
    readings: list[tuple[str, str, str]] = []
    if three:
        for i, phase in enumerate("ABC", 1):
            readings.append((f"Voltage {phase}", "V", f"U_AC_{i}"))
        for pair, tag in zip(("AB", "BC", "CA"), ("L1L2", "L2L3", "L3L1"), strict=True):
            readings.append((f"Voltage {pair}", "V", f"U_AC_{tag}"))
        for i, phase in enumerate("ABC", 1):
            readings.append((f"Current {phase}", "A", f"I_AC_{i}"))
    else:
        readings.extend([("Voltage", "V", "U_AC"), ("Current", "A", "I_AC")])
    for name, unit, tag in zip(
        (*POWER, "Power factor"),
        ("W", "var", "VA", ""),
        ("P_AC", "Q_AC", "S_AC", "PF"),
        strict=True,
    ):
        scaled = kilo + unit if unit else ""
        if three:
            for i, phase in enumerate("ABC", 1):
                readings.append((f"{name} {phase}", scaled, f"{tag}_{i}" if unit else ""))
        readings.append((name, scaled, tag))
    readings.append(("Frequency", "Hz", "FREQ"))
    for i, name in enumerate(ENERGY):
        readings.append((name, kilo + ("Wh" if i < 2 else "varh"), ("E_IMP", "E_EXP", "", "")[i]))
    if phase_energy:
        for i, name in enumerate(ENERGY):
            for phase in "ABC":
                readings.append((f"{name} {phase}", "kWh" if i < 2 else "kvarh", ""))
    result = [_row(2 * i, n, u, tag=t) for i, (n, u, t) in enumerate(readings)]
    # The 1100 has no 0200 block. 0204 on MCT2 says reactive but gives VA.
    # MCT4's 0215–0218 show no PF precision. Never infer either field.
    if family != "MCT1-1100":
        for i, (name, unit, _) in enumerate(readings):
            if (
                i >= (26 if three else 7)
                or (family == "MCT2" and i == 4)
                or (three and 21 <= i <= 24)
            ):
                continue
            physical = unit.removeprefix("k")
            gain = {
                "V": "0.1",
                "A": "0.01",
                "W": "10",
                "var": "10",
                "VA": "10",
                "": "0.001",
                "Hz": "0.01",
            }[physical]
            result.append(_row(0x200 + i, "Integer " + name, physical, "I16", gain))
    return result


def _energy(family: str, tariff: bool) -> list[Row]:
    """Tables pp. 3–5. MCT4-45 and -35 require external CT ratio for 0106–0117."""
    names = (*ENERGY, "Apparent energy", *(f"Reactive quadrant {n}" for n in range(1, 5)))
    # The 140 marks 010C both measured and reserved.
    prefix = "Counter (secondary on CT) " if family == "MCT4" else "Counter "
    rows = []
    for i, name in enumerate(names[:3] if family == "MCT1-140" else names):
        unit = "Wh" if i < 2 else ("VAh" if i == 4 else "varh")
        rows.append(_row(0x106 + 2 * i, prefix + name, unit, "I32", "10"))
    if tariff:
        # MCT2 and MCT4 explicitly end the table at 013F despite the broader heading.
        months = 12 if family.startswith("MCT1") else 3
        periods = (
            ("Total", "P1", "P2", "P3", "P4")
            if months == 12
            else ("Total", "Pointe", "Pleine", "Normale", "Creuse")
        )
        for group in range(months + 1):
            when = "All months" if not group else f"Month M-{group - 1}"
            for slot, period in enumerate(periods):
                rows.append(
                    _row(
                        0x118 + 10 * group + 2 * slot,
                        f"Active energy {when} {period}",
                        "Wh",
                        "I32",
                        "10",
                    )
                )
    return rows


def _extremes(family: str) -> list[Row]:
    """Only listed read-only extrema and demand records, excluding reserved slots."""
    rows = []
    specs = (
        ("Phase voltage", "V", "0.1"),
        ("Line voltage", "V", "0.1"),
        ("Current", "A", "0.01"),
        (POWER[0], "W", "10"),
        (POWER[1], "var", "10"),
        (POWER[2], "VA", "10"),
    )
    if family.startswith("MCT1"):
        # p.4 repeated 12-register extrema blocks and four-register demand blocks.
        for group, period in enumerate(("History", "M-0", "M-1", "M-2")):
            for i in range(12):
                if i in (1, 7) or (i == 6 and family == "MCT1-140"):
                    continue
                name, unit, gain = specs[i % 6]
                kind = "max" if i < 6 else "min"
                rows.append(
                    _row(0x600 + 12 * group + i, f"{period} {kind} {name}", unit, "I16", gain)
                )
        for group, period in enumerate(
            ("Current", "Previous", "Peak", "Peak M-0", "Peak M-1", "Peak M-2")
        ):
            for i, (name, unit, gain) in enumerate(specs[2:]):
                rows.append(
                    _row(0x630 + 4 * group + i, f"{period} demand {name}", unit, "I16", gain)
                )
    else:
        for group, period in enumerate(("Max", "Max M-0")):
            for i, (name, unit, gain) in enumerate((*specs, *specs[3:])):
                if i == 1 and family == "MCT2":
                    continue
                category = "demand " if i >= 6 else ""
                rows.append(
                    _row(0x600 + 9 * group + i, f"{period} {category}{name}", unit, "I16", gain)
                )
        for i, (name, unit, gain) in enumerate(specs[3:]):
            rows.append(_row(0x612 + i, "Demand " + name, unit, "I16", gain))
        if family == "MCT4":
            for i, (name, unit, gain) in enumerate(specs):
                rows.append(_row(0x615 + i, "Average " + name, unit, "I16", gain))
    return rows


def profiles() -> dict[str, list[Row]]:
    result = {}
    for family in FAMILIES:
        for tariff in (False, True):
            model = family + ("T" if family.startswith("MCT1") else "-T") if tariff else family
            for phase in (False, True) if family == "MCT4" else (False,):
                name = model + ("_PhaseEnergy" if phase else "")
                rows = _instantaneous(family, phase) + _energy(family, tariff) + _extremes(family)
                result[name] = sorted(rows, key=lambda row: int(row["Info2"]))
    return result


def _publish(output: Path) -> Path:
    target = output / "Lettel"
    if target.exists() or target.is_symlink():
        raise FileExistsError(target)
    output.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output) as temp:
        stage = Path(temp) / "Lettel"
        for model, rows in profiles().items():
            stem = f"MET_Lettel_{model}_Generic"
            csv = stage / model / "WebdynSunPM" / f"{stem}.csv"
            ini = stage / model / "WebdynSun" / f"{stem}.ini"
            for path in (csv, ini):
                path.parent.mkdir(parents=True)
            config = CSVHeaderConfig(
                manufacturer="Lettel", model=model + " Generic", protocol="Modbus", category="Meter"
            )
            if not Generator().write_output_csv(csv, rows, config=config, validation_strict=True):
                raise ValueError(f"Invalid SunPM profile for {model}")
            ok, issues = verify_file_pillars(csv, strict_crlf=True)
            if not ok:
                raise ValueError(issues)
            ok, omissions = convert_sunpm_csv_to_webdynsun_ini(csv, ini)
            if not ok or omissions or not verify_webdynsun_ini(ini)[0]:
                raise ValueError(f"Invalid Classic conversion for {model}: {omissions}")
        stage.rename(target)
    return target


def generate(sources: Path, output: Path) -> Path:
    expected = json.loads(TABLES.read_bytes())
    for family in FAMILIES:
        filename = family.lower() + "_table_modbus_fr.pdf"
        with (sources / filename).open("rb") as stream:
            if hashlib.file_digest(stream, "sha256").hexdigest() != expected[filename]["sha256"]:
                raise ValueError(f"Unreviewed table: {filename}")
    return _publish(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sources", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    print(generate(args.sources, args.output))
