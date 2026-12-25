"""Domain pack: Solar Irradiance & Meteorological Weather Stations."""

from __future__ import annotations

import re

from DefFileGenerator.semantics.tags import TagAttribution


def match_weather_sensors(low: str, equipment_type: str = "Sensor") -> TagAttribution | None:
    """Match irradiance, module/ambient temperature, wind, humidity, pressure, and rainfall."""
    _ = equipment_type

    if (
        re.search(r"\bghi\b", low)
        or (
            ("horizontal" in low or "orizzontale" in low)
            and any(
                ctx in low
                for ctx in (
                    "solar",
                    "irradiance",
                    "irradiancia",
                    "irraggiamento",
                    "pyranometer",
                    "radiation",
                    "ensoleillement",
                    "rayonn",
                    "einstrahlung",
                    "globalstrahlung",
                )
            )
        )
        or "globalstrahlung" in low
    ):
        return TagAttribution(
            tag="GHI",
            confidence=0.95,
            evidence="Matched Global Horizontal Irradiance (GHI) label",
            source_rule="pack:weather_sensors:ghi",
        )

    if any(
        k in low
        for k in (
            "poa",
            "plane of array",
            "irradiance",
            "irradiancia",
            "irraggiamento",
            "pyranometer",
            "ensoleillement",
            "einstrahlung",
        )
    ):
        return TagAttribution(
            tag="POA",
            confidence=0.93,
            evidence="Matched Plane-of-Array / solar irradiance label",
            source_rule="pack:weather_sensors:poa",
        )

    if (
        re.search(
            r"\b(?:wind|vent|vitesse\s+du\s+vent|wind\s*speed|velocidad\s+del\s+viento|"
            r"direccion\s+del\s+viento|velocita\s+del\s+vento|direzione\s+del\s+vento|"
            r"windgeschwindigkeit|windrichtung|fengsu|fengxiang)\b",
            low,
        )
        and "vente" not in low
    ):
        if any(
            k in low
            for k in (
                "direction",
                "bearing",
                "angle",
                "direccion",
                "direzione",
                "richtung",
                "fengxiang",
            )
        ):
            return TagAttribution(
                tag="WIND_BEARING",
                confidence=0.93,
                evidence="Matched wind direction/bearing label",
                source_rule="pack:weather_sensors:wind_bearing",
            )
        return TagAttribution(
            tag="WIND_SPEED",
            confidence=0.93,
            evidence="Matched wind speed label",
            source_rule="pack:weather_sensors:wind_speed",
        )

    if any(
        k in low
        for k in (
            "humidity",
            "humidite",
            "luftfeuchtigkeit",
            "humedad",
            "umidita",
            "shidu",
        )
    ):
        return TagAttribution(
            tag="HUMIDITY",
            confidence=0.93,
            evidence="Matched relative humidity label",
            source_rule="pack:weather_sensors:humidity",
        )

    if any(
        k in low
        for k in (
            "pressure",
            "pression",
            "luftdruck",
            "presion",
            "pressione",
            "qiya",
        )
    ):
        return TagAttribution(
            tag="PRESSURE",
            confidence=0.92,
            evidence="Matched barometric pressure label",
            source_rule="pack:weather_sensors:pressure",
        )

    if re.search(r"\b(?:rain(?:fall)?|pluie|lluvia|pioggia|niederschlag|jiangyuliang)\b", low):
        return TagAttribution(
            tag="RAIN",
            confidence=0.92,
            evidence="Matched rainfall/precipitation label",
            source_rule="pack:weather_sensors:rain",
        )

    if any(k in low for k in ("temperature", "temp", "temperatur", "temperatura", "wendu")):
        if any(
            k in low
            for k in (
                "ambient",
                "ambiante",
                "umgebung",
                "ambiente",
                "huanjing",
                "outdoor",
                "outside",
                "aussen",
            )
        ):
            return TagAttribution(
                tag="TEMP_AMB",
                confidence=0.94,
                evidence="Matched ambient/outdoor temperature label",
                source_rule="pack:weather_sensors:temp_amb",
            )
        if any(
            k in low
            for k in (
                "cell",
                "module",
                "panel",
                "modul",
                "celula",
                "modulo",
                "cella",
            )
        ):
            return TagAttribution(
                tag="TEMP_CELL",
                confidence=0.94,
                evidence="Matched PV cell/module temperature label",
                source_rule="pack:weather_sensors:temp_cell",
            )

    return None


__all__ = ["match_weather_sensors"]
