"""Build the read-only Lettel MAP4-3415 profile from its pinned French register table.

Run python -m scripts.generate_lettel --output scratch/lettel. See pages 2 and
7 for FC03, unshifted hexadecimal addresses and big-endian signed integers.
Only section 3 scalar measurements and unambiguous five-counter blocks are used.
Packed events, configuration, abbreviated ranges and conflicting history are excluded.
"""

import argparse
import hashlib
import io
import re
from pathlib import Path
from tempfile import TemporaryDirectory

import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

TABLE = Path(__file__).resolve().parents[1] / "sources/Lettel/map4-3415_table_modbus_fr.pdf"
DIGEST = "6d8c47c652e2f7c8668d312b44d826703fce15edb10a92c4ee73580e73f93c82"
STEM = "MET_Lettel_MAP4-3415_Generic"
TAGS = (
    "U_AC_1 U_AC_2 U_AC_3 U_AC_L1L2 U_AC_L2L3 U_AC_L3L1 I_AC_1 I_AC_2 I_AC_3 "
    "P_AC_1 P_AC_2 P_AC_3 P_AC Q_AC_1 Q_AC_2 Q_AC_3 Q_AC S_AC PF FREQ E_IMP E_EXP"
).split()
TARIFFS = ("total", "pointe", "pleine", "normale", "creuse")


def measurements(source: Path) -> list[dict[str, str]]:
    raw = source.read_bytes()
    if hashlib.sha256(raw).hexdigest() != DIGEST:
        raise ValueError("Unreviewed MAP4-3415 table")
    with pdfplumber.open(io.BytesIO(raw)) as pdf:
        lines = [line for page in pdf.pages[7:17] for line in page.extract_text().splitlines()]

    rows: dict[int, dict[str, str]] = {}
    tags = dict(enumerate(TAGS))

    def add(address: int, name: str, dtype: str, unit: str, scale: str = "1") -> None:
        if address in rows:
            raise ValueError(f"Duplicate measurement at {address:04X}")
        rows[address] = dict(
            Info1="3",
            Info2=str(address),
            Info3=dtype,
            Info4="",
            Name=name,
            Tag=tags.get((address - 6) // 2, "") if dtype == "F32" else "",
            CoefA=scale,
            CoefB="0",
            Unit={"℃": "degC", "--": "", "°": "deg"}.get(unit, unit),
            Action="4",
        )

    for line in lines:
        match = re.fullmatch(r"([0-9A-F]{4})(?:-([0-9A-F]{4}))? (Float|Long|Int) (.+) R", line)
        if not match:
            continue
        start, end, kind, value = match.groups()
        addr = int(start, 16)
        last = int(end or start, 16)
        if last - addr != int(kind != "Int"):
            continue
        if kind == "Float":
            name, unit = value.rsplit(" ", 1)
            add(addr, name, "F32", unit)
        elif 0x106 <= addr <= 0x496 and addr not in {0x140, 0x309}:
            # 0140 prints "1arh"; 0309 has no scaling. Never infer either.
            if value.endswith(" s"):
                add(addr, value[:-2], "I32", "s")
                continue
            fields = re.fullmatch(r"(.+?) (1|0\.1|0\.01|0\.001) ?(\S*)", value)
            if not fields:
                raise ValueError(line)
            name, scale, unit = fields.groups()
            if addr < 0x200:
                name = "Secondaire " + name
            if addr == 0x30D:
                # The manual repeats the name of the F32 percentage at 0040.
                name += " (030D)"
            add(addr, name, "I16" if kind == "Int" else "I32", unit, scale)

    # p.11: exclude both blocks sharing address 01CD. pp.15–16: no
    # decomposition is possible for the ambiguous bidirectional daily pairs.
    blocks = {0x17E: "cumul"}
    blocks.update({0x188 + 10 * m: f"mois M-{m}" for m in range(12) if m not in (6, 7)})
    blocks.update({0x4DE + 10 * d: f"importée J-{d}" for d in range(31)})
    addresses = {line.split()[0] for line in lines if line.strip()}
    for base, period in blocks.items():
        if f"{base:04X}-{base + 9:04X}" not in addresses:
            raise ValueError(f"Missing tariff block {base:04X}")
        for offset, tariff in enumerate(TARIFFS):
            add(base + 2 * offset, f"Énergie active {period} {tariff}", "I32", "Wh")
    if len(rows) != 445:
        raise ValueError(f"Incomplete MAP4-3415 extraction: {len(rows)} measurements")
    return [rows[k] for k in sorted(rows)]


def generate(output: Path, source: Path = TABLE) -> Path:
    target = output / "Lettel" / "MAP4-3415"
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        raise FileExistsError(target)
    rows = measurements(source)
    with TemporaryDirectory(dir=target.parent) as temp:
        stage = Path(temp) / "Lettel" / target.name
        csv = stage / "WebdynSunPM" / f"{STEM}.csv"
        ini = stage / "WebdynSun" / f"{STEM}.ini"
        for path in (csv, ini):
            path.parent.mkdir(parents=True)
        config = CSVHeaderConfig(
            manufacturer="Lettel", model="MAP4-3415 Generic", protocol="Modbus", category="Meter"
        )
        if not Generator().write_output_csv(csv, rows, config=config, validation_strict=True):
            raise ValueError("Invalid SunPM profile")
        ok, issues = verify_file_pillars(csv, strict_crlf=True)
        if not ok:
            raise ValueError(issues)
        ok, omissions = convert_sunpm_csv_to_webdynsun_ini(csv, ini)
        if not ok or omissions or not verify_webdynsun_ini(ini)[0]:
            raise ValueError(f"Invalid Classic conversion: {omissions}")
        stage.rename(target)
    return target


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    print(generate(parser.parse_args().output))
