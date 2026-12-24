#!/usr/bin/env python3
"""CLI metadata inference, logging setup, and source/output path guards."""

from __future__ import annotations

import logging
import re
import sys
import threading
from pathlib import Path

from DefFileGenerator.io_utils import paths_refer_to_same_file

ALLOWED_EXTENSIONS = frozenset(
    {".pdf", ".xlsx", ".xls", ".xlsm", ".xltx", ".xltm", ".csv", ".tsv", ".txt", ".xml", ".json"}
)
_VERSION_LOCK = threading.Lock()
RE_SLUGIFY = re.compile(r"[^a-zA-Z0-9]")


def _guard_source_output(input_file: str | None, output: str | None) -> None:
    if input_file and output and paths_refer_to_same_file(input_file, output):
        logging.error("The output file must differ from the source file, even with --force.")
        sys.exit(1)


def setup_logging(verbose: bool = False, quiet: bool = False) -> None:
    """
    Configures console logging severity.

    Args:
        verbose: Enables DEBUG level logging.
        quiet: Suppresses INFO logging; only WARNING and ERROR are displayed.
    """
    level = logging.DEBUG if verbose else (logging.WARNING if quiet else logging.INFO)
    logging.basicConfig(level=level, format="%(levelname)s: %(message)s", force=True)


def _get_default_output(manufacturer: str, model: str) -> str:
    """
    Generates a standardized filename from manufacturer and model strings.

    Args:
        manufacturer: Manufacturer brand name (e.g. "Huawei").
        model: Equipment model identifier (e.g. "SUN2000").

    Returns:
        str: Output definition filename formatted as `<mfg>_<model>_definition.csv`.
    """
    m = RE_SLUGIFY.sub("_", manufacturer).lower()
    md = RE_SLUGIFY.sub("_", model).lower()
    return f"{m}_{md}_definition.csv"


KNOWN_MANUFACTURERS: tuple[str, ...] = (
    "Huawei",
    "SMA",
    "ABB",
    "SolarEdge",
    "GoodWe",
    "Growatt",
    "Sungrow",
    "Fronius",
    "Sofar",
    "SofarSolar",
    "Janitza",
    "Kaco",
    "Lettel",
    "Siebert",
    "Chint",
    "Atess",
    "Victron",
    "Socomec",
    "Legrand",
    "Acrel",
    "CarloGavazzi",
    "Carlo Gavazzi",
    "Hukseflux",
    "KippZonen",
    "Kipp & Zonen",
    "Delta",
    "Schneider",
    "FoxESS",
    "Fox ESS",
    "Dyness",
    "Mars",
    "MarsRenewable",
    "Mars Renewable",
    "Enphase",
    "Ingeteam",
    "Solax",
    "Deye",
    "ElMeasure",
    "Webdyn",
    "Answer Drives",
    "AnswerDrives",
    "X7",
    "X7 Energy",
    "X7 BESS",
)


def infer_metadata_from_filename(filepath: str | Path) -> tuple[str, str, str]:
    """
    Infers manufacturer, model, and equipment category from a document filepath.

    Args:
        filepath: Path to the documentation file.

    Returns:
        tuple[str, str, str]: (manufacturer, model, category)
    """
    path_obj = Path(filepath)
    stem = path_obj.stem
    full_str = f"{path_obj.parent.name} {stem}".lower()

    # 1. Infer Manufacturer (word-boundary match, longest first to avoid prefix collisions)
    matched_mfg = "Manufacturer"
    for mfg in sorted(KNOWN_MANUFACTURERS, key=len, reverse=True):
        if re.search(rf"(?<![a-z0-9]){re.escape(mfg.lower())}(?![a-z0-9])", full_str):
            matched_mfg = mfg
            break
    if matched_mfg == "AnswerDrives":
        matched_mfg = "Answer Drives"
    elif matched_mfg == "Manufacturer" and ("solargate" in full_str or "adsolargate" in full_str):
        matched_mfg = "Answer Drives"

    # 2. Infer Category (token-based to prevent substring collisions like 'meter' in 'pyranometer' or 'io' in 'action')
    lower_tokens = set(re.findall(r"[a-z0-9]+", stem.lower()))
    stem_lower = stem.lower()

    category = "Inverter"
    if any(
        k in lower_tokens or k in stem_lower
        for k in (
            "pyranometer",
            "pyranometre",
            "dustiq",
            "smp",
            "weather",
            "meteo",
            "irradiance",
            "sensor",
            "capteur",
        )
    ):
        category = "Sensor"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in ("meter", "compteur", "analyseur", "diris", "em24", "dtsd", "m4m", "lg41")
    ):
        category = "Meter"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in (
            "battery",
            "batterie",
            "bms",
            "bess",
            "storage",
            "rack",
            "cell",
            "dh200y",
            "dh200f",
            "dh100f",
            "dyness",
        )
    ):
        category = "Battery"
    elif any(
        k in lower_tokens or k in stem_lower
        for k in ("smartlogger", "gateway", "passerelle", "sl3000", "ccgx")
    ) or ("logger" in lower_tokens and "smart" in lower_tokens):
        category = "Communication"
    elif (
        "sens_io" in stem_lower
        or "io" in lower_tokens
        or any(k in lower_tokens for k in ("di", "do", "relay"))
    ):
        category = "Io"
    elif any(k in lower_tokens for k in ("inverter", "onduleur", "sun2000", "stp", "pvs", "ktl")):
        category = "Inverter"

    # 3. Infer Model
    if "solargate" in stem_lower:
        clean_model = "Solargate"
    else:
        clean_stem = stem
        if matched_mfg != "Manufacturer":
            clean_stem = re.sub(re.escape(matched_mfg), "", clean_stem, flags=re.IGNORECASE)
        clean_stem = re.sub(
            r"^(INV_|MET_|SEN_|BAT_|COM_|OTH_)", "", clean_stem, flags=re.IGNORECASE
        )
        clean_model = re.sub(r"[_\s]+", "-", clean_stem.strip("_- "))
        if not clean_model:
            clean_model = "Model"

    return matched_mfg, clean_model, category
