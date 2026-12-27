"""Lufft Smart Weather Sensors, 48.7230-WSX-E V37 (09/2017).

The profile table follows the instrument list on pp. 7–10. Metric units are from
pp. 15–22 and FC04 addresses, signedness and scale divisors from pp. 128–135.
Exclude external accessories, compass options (device version 030+), first-read
activation of standard deviations, and reset-on-read precipitation and particle
counters. WS301 also covers WS302, WS303, WS304 and WS310. WS501 also covers
WS502, WS503, WS504 and WS510. WS600 retains its existing catalog path and header.
"""

from __future__ import annotations

import hashlib
import json
import os
import time
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import NamedTuple

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.io_utils import staged_text_output
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

_MANUAL = "Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf"
_MANUAL_BYTES = 4_747_702
_SHA256 = "43f8504f76014f8a4a04b757382d840a695949e98d20faac0f446b11fd684d8b"


class _Point(NamedTuple):
    address: int
    name: str
    unit: str = ""
    tag: str = ""
    divisor: int = 10
    dtype: str = "I16"


def _status(address: int, name: str) -> _Point:
    return _Point(address, name, divisor=1, dtype="U16")


def _series(start: int, name: str, unit: str, tag: str = "") -> tuple[_Point, ...]:
    return tuple(
        _Point(start + offset, name + suffix, unit, tag if offset == 0 else "")
        for offset, suffix in enumerate(("", " minimum", " maximum", " average"))
    )


_COMMON = (_status(0, "Device identification"), _status(1, "Device status"))
_WEATHER = (
    _status(2, "Temperature and dew point status"),
    _status(3, "Humidity status"),
    _status(4, "Mixing ratio and pressure status"),
    *_series(10, "Relative humidity", "%", "HUMIDITY"),
    *_series(14, "Relative air pressure", "hPa", "PRESSURE"),
    *_series(31, "Air temperature", "degC", "TEMP_AMB"),
    *_series(35, "Dew point", "degC"),
    *_series(71, "Absolute humidity", "g/m3"),
    *_series(75, "Mixing ratio", "g/kg"),
    *_series(79, "Absolute air pressure", "hPa"),
    _Point(98, "Wet bulb temperature", "degC"),
    _Point(100, "Specific enthalpy", "kJ/kg"),
    _Point(101, "Air density", "kg/m3", divisor=1000),
)
_WIND = (
    _Point(18, "Wind direction", "deg", "WIND_BEARING"),
    _Point(19, "Direction at minimum wind speed", "deg"),
    _Point(20, "Direction at maximum wind speed", "deg"),
    _Point(21, "Wind direction vector average", "deg"),
    _Point(22, "Wind direction fast", "deg"),
    _Point(26, "Wind measurement quality", "%", divisor=1, dtype="U16"),
    _Point(40, "Wind sensor heating temperature", "degC"),
    *_series(42, "Wind speed", "m/s", "WIND_SPEED"),
    _Point(46, "Wind speed vector average", "m/s"),
    _Point(47, "Wind speed fast", "m/s"),
    _Point(109, "Wind measurement quality fast", "%", divisor=1, dtype="U16"),
)
_RAIN = (
    _Point(25, "Precipitation type", divisor=1),
    _Point(48, "Accumulated precipitation", "mm", divisor=100, dtype="U16"),
    _Point(50, "Precipitation intensity", "mm/h", divisor=100, dtype="U16"),
)
_RADAR = (*_RAIN, _Point(41, "Precipitation sensor heating temperature", "degC"))
_SOLAR = (_status(6, "Global radiation status"), *_series(27, "Global radiation", "W/m2", "GHI"))
_LIGHTNING = (
    _status(7, "Lightning and external input status"),
    _status(110, "Lightning events per minute"),
    _status(111, "Lightning events in interval"),
)
_WS100 = (
    _Point(102, "Precipitation intensity per minute", "mm/min", divisor=10000, dtype="U16"),
    *_series(149, "Unshielded service temperature", "degC"),
)
# Register 5 covers both wind and rain. Only include it once per device.
_STATUS = _status(5, "Wind and precipitation status")
_WIND_WEATHER = (*_WEATHER, _STATUS, *_WIND, _Point(39, "Wind chill temperature", "degC"))
_PROFILES = {
    "WS100": (_STATUS, *_RADAR, *_WS100),
    "WS200": (_STATUS, *_WIND),
    "WS300": _WEATHER,
    "WS301": (*_WEATHER, *_SOLAR),
    "WS400": (*_WEATHER, _STATUS, *_RADAR),
    "WS401": (*_WEATHER, _STATUS, *_RAIN),
    "WS500": _WIND_WEATHER,
    # Preserve the alternate speed units used in the existing WS501 and WS600 files.
    "WS501": (*_WIND_WEATHER, *_SOLAR, _Point(83, "Wind speed in km/h", "km/h")),
    "WS600": (
        *_WIND_WEATHER,
        *_RADAR,
        _Point(86, "Wind speed average in km/h", "km/h"),
        _Point(89, "Wind speed minimum in knots", "kts"),
        _Point(90, "Wind speed maximum in knots", "kts"),
        _Point(91, "Wind speed average in knots", "kts"),
    ),
    "WS601": (*_WIND_WEATHER, *_RAIN),
    "WS700": (*_WIND_WEATHER, *_RADAR, *_SOLAR),
    "WS800": (*_WIND_WEATHER, *_RADAR, *_SOLAR, *_LIGHTNING),
}


def _row(point: _Point) -> dict[str, str]:
    return {
        "Info1": "4",
        "Info2": str(point.address),
        "Info3": point.dtype,
        "Info4": "",
        "Name": point.name,
        "Tag": point.tag,
        "CoefA": f"{1 / point.divisor:.6f}",
        "CoefB": "0.000000",
        "Unit": point.unit,
        "Action": "4",
    }


def _rename_dir_with_retry(src: Path, dst: Path) -> None:
    """Rename *src* to *dst*, retrying transient Windows AV/indexer PermissionError."""
    max_attempts = 8 if os.name == "nt" else 1
    for attempt in range(max_attempts):
        if dst.exists() or dst.is_symlink():
            raise FileExistsError(dst)
        try:
            src.rename(dst)
            return
        except PermissionError:
            if attempt + 1 >= max_attempts:
                raise
            time.sleep(min(0.2, 0.05 * (attempt + 1)))


def generate_lufft_definitions(source: Path, output_root: Path) -> dict[str, Path]:
    """Build the complete V37 batch in a fresh Lufft subdirectory of a staging root."""
    if not source.is_file() or source.stat().st_size != _MANUAL_BYTES:
        raise ValueError("Expected the archived Lufft V37 manual")
    with source.open("rb") as stream:
        if hashlib.file_digest(stream, "sha256").hexdigest() != _SHA256:
            raise ValueError("Unrecognized Lufft manual revision")
    target = output_root / "Lufft"
    if target.exists() or target.is_symlink():
        raise FileExistsError(target)
    output_root.mkdir(parents=True, exist_ok=True)
    paths = {}
    with TemporaryDirectory(dir=output_root) as tmp:
        batch = Path(tmp) / "Lufft"
        for model, points in _PROFILES.items():
            legacy = model == "WS600"
            key = model if legacy else f"{model}_UMB"
            prefix = "MET" if legacy else "SEN"
            stem = f"{prefix}_Lufft_{key}_Generic"
            folder = batch / key
            csv_path = folder / "WebdynSunPM" / f"{stem}.csv"
            ini_path = folder / "WebdynSun" / f"{stem}.ini"
            csv_path.parent.mkdir(parents=True)
            ini_path.parent.mkdir()
            # Versioning retains archived source references when no local copy exists.
            source_info = {
                "filename": _MANUAL,
                "size_bytes": _MANUAL_BYTES,
                "sha256": _SHA256,
            }
            with staged_text_output(folder / "VERSIONS.json") as ledger:
                json.dump({"sources": [source_info]}, ledger)
            header = CSVHeaderConfig(
                manufacturer="Lufft",
                model="WS600 Generic" if legacy else f"{model}-UMB",
                category="Meter" if legacy else "Sensor",
            )
            rows = (_row(point) for point in sorted((*_COMMON, *points)))
            if not Generator.write_output_csv(csv_path, rows, header, validation_strict=True):
                raise ValueError(f"Invalid Lufft definition for {key}")
            ok, skipped = convert_sunpm_csv_to_webdynsun_ini(csv_path, ini_path)
            if not ok or skipped:
                raise ValueError(f"Incomplete Lufft conversion for {key}: {skipped}")
            paths[key] = target / csv_path.relative_to(batch)
        _rename_dir_with_retry(batch, target)
    return paths
