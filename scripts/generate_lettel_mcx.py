"""Build FC04 monitoring profiles from Lettel MCX section 2.1, offline."""

import argparse
import hashlib
import io
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory

import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini, verify_webdynsun_ini

SOURCES = Path(__file__).parent / "data/lettel_sources.json"
# File stem, last page of section 2.1, expected number of F32 measurements.
TABLES = {
    "MCX1_MCX2": ("MCX1_MCX2", 6, 406),
    "MCX2": ("mcx2", 2, 39),
    "MCX4": ("MCX4", 6, 339),
    "MCX4-34": ("mcx4-34", 4, 102),
    "MCX2-6MOD": ("MCX2-6MOD", 7, 211),
}
UNITS = {"None": "", "Aucun": "", "Degrees": "deg", "Degrés": "deg", "％": "%"}
COMMON = {48: "FREQ", 1280: "E_IMP", 1282: "E_EXP", 1284: "E_TOT", 1288: "EQ_IMP", 1290: "EQ_EXP"}
SINGLE = {0: "U_AC", 6: "I_AC", 12: "P_AC", 18: "Q_AC", 24: "S_AC", 30: "PF"}
TOTAL = {50: "P_AC", 52: "Q_AC", 54: "S_AC", 56: "PF", 60: "I_AC"}


def parse_table(model: str, raw: bytes) -> list[dict[str, str]]:
    stem, pages, expected = TABLES[model]
    src = json.loads(SOURCES.read_bytes())[stem + "_table_modbus_fr.pdf"]
    if hashlib.sha256(raw).hexdigest() != src["sha256"]:
        raise ValueError(f"Unreviewed table for {model}")
    tags = dict(COMMON)
    if model.startswith("MCX4"):
        for base, tag in SINGLE.items():
            for n in range(3):
                tags[base + 2 * n] = f"{tag}_{n + 1}"
        tags.update(TOTAL)
    elif model == "MCX2-6MOD":
        tags.update(TOTAL)
        tags[0] = "U_AC"
    else:
        tags.update(SINGLE)
    rows = {}
    with pdfplumber.open(io.BytesIO(raw)) as pdf:
        for page in pdf.pages[:pages]:
            for table in page.extract_tables():
                for cells in table:
                    if not {"Float", "Flottant", "Nombre\nà virgule\nflottante"}.intersection(
                        cells
                    ):
                        continue
                    label, size, _, unit, hi, lo = [c for c in cells if c]
                    addr = int(hi + lo, 16)
                    label = " ".join(label.split())
                    label = re.split(r"[(（]", label)[0].strip(" .")
                    if model == "MCX2-6MOD" and addr >= 0x8000:
                        channel = ("A1", "A2", "A3", "B1", "B2", "B3")[(addr >> 12) - 8]
                        label = f"{channel} {label}"
                    # Each 20-byte energy record lists total, then tariffs 1..4.
                    suffixes = {"4": [""], "20": [" total", " T1", " T2", " T3", " T4"]}[size]
                    for i, suffix in enumerate(suffixes):
                        a = addr + 2 * i
                        if a % 2 or a in rows or not label:
                            raise ValueError(f"Invalid {model} measurement at {a:04X}")
                        rows[a] = dict(
                            Info1="4",
                            Info2=str(a),
                            Info3="F32",
                            Info4="",
                            Name=label + suffix,
                            Tag=tags.get(a, ""),
                            CoefA="1",
                            CoefB="0",
                            Unit=UNITS.get(unit, unit),
                            Action="4",
                        )
    if len(rows) != expected or len({r["Name"].casefold() for r in rows.values()}) != expected:
        raise ValueError(f"{model}: expected {expected} unique measurements, got {len(rows)} rows")
    return [rows[k] for k in sorted(rows)]


def write_pair(root: Path, model: str, rows: list[dict[str, str]]) -> None:
    folder = root / model
    stem = f"MET_Lettel_{model}_Generic"
    csv = folder / "WebdynSunPM" / (stem + ".csv")
    ini = folder / "WebdynSun" / (stem + ".ini")
    for p in (csv, ini):
        p.parent.mkdir(parents=True)
    config = CSVHeaderConfig(
        manufacturer="Lettel", model=model + " Generic", protocol="Modbus", category="Meter"
    )
    if not Generator().write_output_csv(csv, rows, config=config, validation_strict=True):
        raise ValueError(model)
    ok, issues = verify_file_pillars(csv, strict_crlf=True)
    if not ok:
        raise ValueError(issues)
    ok, issues = convert_sunpm_csv_to_webdynsun_ini(csv, ini, max_gap=0, max_read_regs=32)
    if not ok or issues or not verify_webdynsun_ini(ini)[0]:
        raise ValueError((model, issues))


def generate(sources: Path, output: Path) -> None:
    if output.exists():
        raise FileExistsError(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as temp:
        stage = Path(temp) / "profiles"
        for model, (stem, _, _) in TABLES.items():
            rows = parse_table(model, (sources / (stem + "_table_modbus_fr.pdf")).read_bytes())
            base = [
                r
                for r in rows
                if int(r["Info2"]) < 0x538
                or (
                    model == "MCX2-6MOD"
                    and int(r["Info2"]) >= 0x8000
                    and int(r["Info2"]) % 4096 < 0xF0
                )
            ]
            write_pair(stage / "Lettel", model, base)
            write_pair(stage / "Lettel", model + "_Tariffs", rows)
        stage.rename(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sources", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    generate(args.sources, args.output)
