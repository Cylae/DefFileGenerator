"""Certified Global Expansion definitions (Waves 1-3: Archived + Live-Sourced Specs).

Covers primary manufacturer documentation archived in ``sources/``:
- Apogee Instruments: SP-522, SQ-522, SI-500, SI-5HR
- Campbell Scientific: CS241DM, MetSENS200, MetSENS300, MetSENS500, MetSENS550/600
- Comet System: T0310/T0410, T3311/T3411/T7310/T7410, T3419/T7311/T7411, Tx5xx
- Elsner Elektronik: P03/3-Modbus, P03/3-Modbus-GPS
- Measurlogic: DTS AC Series, DTS DC Series (R23D)
- Morningstar: SunSaver MPPT (v11)
- Rayleigh Instruments: RI-F400-C
- Veris Industries: E50B1/C2/C3, E50C1A
- WattNode (Continental Control Systems): WND-WR-MB (FW33)
- E+E Elektronik: EE071, EE160, EE650, EE800, EE872
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini


class ExpansionPoint(NamedTuple):
    """Single verified Modbus register definition."""

    address: int
    fc: int
    name: str
    dtype: str
    coef_a: str = "1"
    coef_b: str = "0"
    unit: str = ""
    tag: str = ""
    action: str = "4"


class ExpansionProfileSpec(NamedTuple):
    """Declarative specification for one verified manufacturer/model definition."""

    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    source_sha256: str
    source_bytes: int
    description: str
    points: tuple[ExpansionPoint, ...]


_APOGEE_SI_POINTS: tuple[ExpansionPoint, ...] = (
    ExpansionPoint(0, 3, "Target Temperature", "F32", unit="degC", tag="TEMP_MOD"),
    ExpansionPoint(2, 3, "Sensor Body Temperature", "F32", unit="degC", tag="TEMP_INT"),
    ExpansionPoint(4, 3, "Detector Voltage", "F32", unit="mV"),
    ExpansionPoint(6, 3, "Thermistor Voltage", "F32", unit="mV"),
    ExpansionPoint(10, 3, "Device Status", "F32", tag="STATUS"),
    ExpansionPoint(12, 3, "Firmware Version", "F32"),
)

_COMET_MULTI_POINTS: tuple[ExpansionPoint, ...] = (
    ExpansionPoint(48, 3, "Measured Temperature", "I16", coef_a="0.1", unit="degC", tag="TEMP_AMB"),
    ExpansionPoint(49, 3, "Relative Humidity", "I16", coef_a="0.1", unit="%", tag="HUMIDITY"),
    ExpansionPoint(50, 3, "Computed Quantity", "I16", coef_a="0.1"),
    ExpansionPoint(51, 3, "Atmospheric Pressure", "I16", coef_a="0.1", unit="hPa", tag="PRESSURE"),
    ExpansionPoint(52, 3, "Dew Point Temperature", "I16", coef_a="0.1", unit="degC"),
    ExpansionPoint(53, 3, "Absolute Humidity", "I16", coef_a="0.1", unit="g/m3"),
    ExpansionPoint(54, 3, "Specific Humidity", "I16", coef_a="0.1", unit="g/kg"),
    ExpansionPoint(55, 3, "Mixing Ratio", "I16", coef_a="0.1", unit="g/kg"),
    ExpansionPoint(56, 3, "Specific Enthalpy", "I16", coef_a="0.1", unit="kJ/kg"),
)

_ELSNER_BASE_POINTS: tuple[ExpansionPoint, ...] = (
    ExpansionPoint(0, 4, "Outdoor Temperature", "I16", coef_a="0.1", unit="degC", tag="TEMP_AMB"),
    ExpansionPoint(1, 4, "Sun Sensor South", "U16", unit="klx"),
    ExpansionPoint(2, 4, "Sun Sensor West", "U16", unit="klx"),
    ExpansionPoint(3, 4, "Sun Sensor East", "U16", unit="klx"),
    ExpansionPoint(4, 4, "Light Illuminance", "U16", unit="lx"),
    ExpansionPoint(5, 4, "Wind Speed", "U16", coef_a="0.1", unit="m/s", tag="WIND_SPEED"),
)

_METSENS500_POINTS: tuple[ExpansionPoint, ...] = (
    ExpansionPoint(0, 3, "Wind Direction", "F32", unit="deg", tag="WIND_DIR"),
    ExpansionPoint(2, 3, "Wind Speed", "F32", unit="m/s", tag="WIND_SPEED"),
    ExpansionPoint(4, 3, "Compass Heading", "F32", unit="deg"),
    ExpansionPoint(6, 3, "Barometric Pressure", "F32", unit="hPa", tag="PRESSURE"),
    ExpansionPoint(8, 3, "Relative Humidity", "F32", unit="%", tag="HUMIDITY"),
    ExpansionPoint(10, 3, "Air Temperature", "F32", unit="degC", tag="TEMP_AMB"),
    ExpansionPoint(12, 3, "Dew Point Temperature", "F32", unit="degC"),
    ExpansionPoint(14, 3, "Supply Voltage", "F32", unit="V"),
    ExpansionPoint(16, 3, "5min Avg Wind Direction", "F32", unit="deg"),
    ExpansionPoint(18, 3, "5min Avg Wind Speed", "F32", unit="m/s"),
    ExpansionPoint(20, 3, "Wind Gust Direction", "F32", unit="deg"),
    ExpansionPoint(22, 3, "Wind Gust Speed", "F32", unit="m/s"),
)


GLOBAL_EXPANSION_SPECS: tuple[ExpansionProfileSpec, ...] = (
    # --- ApogeeInstruments (4 models from archived manuals) ---
    ExpansionProfileSpec(
        "ApogeeInstruments",
        "SP_522",
        "SEN",
        "sources/ApogeeInstruments/SP-522-manual.pdf",
        "57d9f3ceffc41358f8e5bcc44112db4be97554aa565146d5fc4a7979290dd786",
        861_702,
        "Apogee SP-522 Digital Thermopile Pyranometer (0-based FC03 F32)",
        (
            ExpansionPoint(0, 3, "Shortwave Radiation", "F32", unit="W/m2", tag="IRRADIANCE"),
            ExpansionPoint(2, 3, "Detector Millivolts", "F32", unit="mV"),
            ExpansionPoint(6, 3, "Device Status", "F32", tag="STATUS"),
            ExpansionPoint(8, 3, "Firmware Version", "F32"),
        ),
    ),
    ExpansionProfileSpec(
        "ApogeeInstruments",
        "SQ_522",
        "SEN",
        "sources/ApogeeInstruments/SQ-522-manual.pdf",
        "19f785b34df07a279ee40055348bd558869b7ca2201fc5c57016e9d9fade7d50",
        1_010_768,
        "Apogee SQ-522 Full-Spectrum Quantum Sensor (0-based FC03 F32)",
        (
            ExpansionPoint(0, 3, "Calibrated PPFD", "F32", unit="umol/m2/s"),
            ExpansionPoint(2, 3, "Detector Millivolts", "F32", unit="mV"),
            ExpansionPoint(4, 3, "Immersed PPFD", "F32", unit="umol/m2/s"),
            ExpansionPoint(6, 3, "Solar Calibrated PPFD", "F32", unit="umol/m2/s"),
            ExpansionPoint(10, 3, "Device Status", "F32", tag="STATUS"),
            ExpansionPoint(12, 3, "Firmware Version", "F32"),
        ),
    ),
    ExpansionProfileSpec(
        "ApogeeInstruments",
        "SI_500",
        "SEN",
        "sources/ApogeeInstruments/SI-500-manual.pdf",
        "a60009ef5c9c40588e3a4adab00452bd56a2fd20800cebbab773acba0903bb35",
        1_020_849,
        "Apogee SI-500 Infrared Radiometer (0-based FC03 F32)",
        _APOGEE_SI_POINTS,
    ),
    ExpansionProfileSpec(
        "ApogeeInstruments",
        "SI_5HR",
        "SEN",
        "sources/ApogeeInstruments/SI-5HR-manual.pdf",
        "0426ca094f07ced9d69bbbc410501eaacff8b1e7dc9be4ec2e73ea47efca7a9c",
        894_643,
        "Apogee SI-5HR Precision Infrared Radiometer (0-based FC03 F32)",
        _APOGEE_SI_POINTS,
    ),
    # --- CampbellScientific (5 models from archived manuals) ---
    ExpansionProfileSpec(
        "CampbellScientific",
        "CS241DM",
        "SEN",
        "sources/CampbellScientific/cs241dm.pdf",
        "ae038a1aa81a391aa526bf1d059ea5234290abda34c1a3e933b7c2f1e32de3a7",
        2_624_618,
        "Campbell Scientific CS241DM Class A Back-of-Module Temperature Sensor (FC04/FC03)",
        (
            ExpansionPoint(0, 4, "Serial Number", "F32"),
            ExpansionPoint(2, 4, "Module Temperature", "F32", unit="degC", tag="TEMP_MOD"),
            ExpansionPoint(4, 4, "Measurement Counter", "F32"),
            ExpansionPoint(6, 4, "Sensor Status", "F32", tag="STATUS"),
            ExpansionPoint(8, 4, "Temperature Range Check", "F32"),
        ),
    ),
    ExpansionProfileSpec(
        "CampbellScientific",
        "MetSENS200",
        "SEN",
        "sources/CampbellScientific/metsens-series_interface-guide.pdf",
        "4caebe8419f65041ff6440af3a38f2a3c1119a636618af07eebd54277bf80fcf",
        2_322_310,
        "Campbell Scientific MetSENS200 Ultrasonic Wind Sensor (0-based FC03)",
        (
            ExpansionPoint(0, 3, "Wind Direction", "F32", unit="deg", tag="WIND_DIR"),
            ExpansionPoint(2, 3, "Wind Speed", "F32", unit="m/s", tag="WIND_SPEED"),
            ExpansionPoint(4, 3, "Compass Heading", "F32", unit="deg"),
            ExpansionPoint(6, 3, "Supply Voltage", "F32", unit="V"),
            ExpansionPoint(8, 3, "5min Avg Wind Direction", "F32", unit="deg"),
            ExpansionPoint(10, 3, "5min Avg Wind Speed", "F32", unit="m/s"),
            ExpansionPoint(12, 3, "Wind Gust Direction", "F32", unit="deg"),
            ExpansionPoint(14, 3, "Wind Gust Speed", "F32", unit="m/s"),
            ExpansionPoint(16, 3, "Sensor Status", "U32", tag="STATUS"),
        ),
    ),
    ExpansionProfileSpec(
        "CampbellScientific",
        "MetSENS300",
        "SEN",
        "sources/CampbellScientific/metsens-series_interface-guide.pdf",
        "4caebe8419f65041ff6440af3a38f2a3c1119a636618af07eebd54277bf80fcf",
        2_322_310,
        "Campbell Scientific MetSENS300 Temp/RH/Pressure Sensor (0-based FC03)",
        (
            ExpansionPoint(0, 3, "Barometric Pressure", "F32", unit="hPa", tag="PRESSURE"),
            ExpansionPoint(2, 3, "Relative Humidity", "F32", unit="%", tag="HUMIDITY"),
            ExpansionPoint(4, 3, "Air Temperature", "F32", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(6, 3, "Dew Point Temperature", "F32", unit="degC"),
            ExpansionPoint(8, 3, "Supply Voltage", "F32", unit="V"),
            ExpansionPoint(10, 3, "Sensor Status", "U32", tag="STATUS"),
        ),
    ),
    ExpansionProfileSpec(
        "CampbellScientific",
        "MetSENS500",
        "SEN",
        "sources/CampbellScientific/metsens-series_interface-guide.pdf",
        "4caebe8419f65041ff6440af3a38f2a3c1119a636618af07eebd54277bf80fcf",
        2_322_310,
        "Campbell Scientific MetSENS500 Compact Weather Sensor (0-based FC03)",
        (
            *_METSENS500_POINTS,
            ExpansionPoint(24, 3, "Sensor Status", "U32", tag="STATUS"),
        ),
    ),
    ExpansionProfileSpec(
        "CampbellScientific",
        "MetSENS550_600",
        "SEN",
        "sources/CampbellScientific/metsens-series_interface-guide.pdf",
        "4caebe8419f65041ff6440af3a38f2a3c1119a636618af07eebd54277bf80fcf",
        2_322_310,
        "Campbell Scientific MetSENS550/600 Weather & Precipitation Sensor (0-based FC03)",
        (
            *_METSENS500_POINTS,
            ExpansionPoint(24, 3, "Total Precipitation", "F32", unit="mm", tag="RAIN"),
            ExpansionPoint(26, 3, "Sensor Status", "U32", tag="STATUS"),
        ),
    ),
    # --- Comet System (4 families from archived manuals) ---
    ExpansionProfileSpec(
        "Comet",
        "T0310_T0410",
        "SEN",
        "sources/Comet/ie-snc-t03_4_10-t5410-07.pdf",
        "567e49f27ff86faccaeacd206f8abe3be26d90f3137984002c6340b1ce6ab9af",
        700_287,
        "Comet T0310/T0410 Modbus RTU Temperature Transmitter (0-based wire 48)",
        (
            ExpansionPoint(
                48, 3, "Measured Temperature", "I16", coef_a="0.1", unit="degC", tag="TEMP_AMB"
            ),
        ),
    ),
    ExpansionProfileSpec(
        "Comet",
        "T3311_T3411_T7310_T7410",
        "SEN",
        "sources/Comet/ie-snc-t33_4_11-t73_4_10-09.pdf",
        "5924f9c23bc0e1c21fae75419a91c2599d4c1e92f8069b8875a34cce705259bb",
        1_080_704,
        "Comet T3311/T3411/T7310/T7410 Temp/RH/Pressure Transmitter (0-based wire 48..56)",
        _COMET_MULTI_POINTS,
    ),
    ExpansionProfileSpec(
        "Comet",
        "T3419_T7311_T7411",
        "SEN",
        "sources/Comet/ie-snc-t3419-t73_4_11-11.pdf",
        "910271795a87996b0b5b8d6a75a0faa8ce9c86bb52dc08a9848f858fc7e9de94",
        1_323_158,
        "Comet T3419/T7311/T7411 Probe Transmitter (0-based wire 48..56)",
        _COMET_MULTI_POINTS,
    ),
    ExpansionProfileSpec(
        "Comet",
        "Tx5xx",
        "SEN",
        "sources/Comet/ie-snc-tx5xx.pdf",
        "f4785e10d22af9ed9ad1e8f2cfede4aba125bcc4fde586993e452edc2c42fb14",
        2_243_891,
        "Comet Tx5xx Ethernet Modbus TCP Web Sensor (0-based wire 48..56)",
        _COMET_MULTI_POINTS,
    ),
    # --- Elsner Elektronik (2 models from live-sourced Manual 2.0 EN) ---
    ExpansionProfileSpec(
        "Elsner",
        "P03_3_Modbus",
        "SEN",
        "sources/Elsner/Elsner_P03_3_Modbus_Manual2_0_EN.pdf",
        "9346edd3933f7a2a889475fbeb808fbf45055d0944eb233b5a13069a5391ce8d",
        120_190,
        "Elsner P03/3-Modbus Weather Station (0-based FC04)",
        _ELSNER_BASE_POINTS,
    ),
    ExpansionProfileSpec(
        "Elsner",
        "P03_3_Modbus_GPS",
        "SEN",
        "sources/Elsner/Elsner_P03_3_Modbus_Manual2_0_EN.pdf",
        "9346edd3933f7a2a889475fbeb808fbf45055d0944eb233b5a13069a5391ce8d",
        120_190,
        "Elsner P03/3-Modbus-GPS Weather Station with Sun Position & UTC (0-based FC04)",
        (
            *_ELSNER_BASE_POINTS,
            ExpansionPoint(7, 4, "UTC Date Day", "U16"),
            ExpansionPoint(8, 4, "UTC Date Month", "U16"),
            ExpansionPoint(9, 4, "UTC Date Year", "U16"),
            ExpansionPoint(10, 4, "UTC Time Hour", "U16"),
            ExpansionPoint(11, 4, "UTC Time Minute", "U16"),
            ExpansionPoint(12, 4, "UTC Time Second", "U16"),
            ExpansionPoint(13, 4, "Sun Azimuth", "U16", coef_a="0.1", unit="deg"),
            ExpansionPoint(14, 4, "Sun Elevation", "I16", coef_a="0.1", unit="deg"),
            ExpansionPoint(15, 4, "GPS Longitude", "I16", coef_a="0.01", unit="deg"),
            ExpansionPoint(16, 4, "GPS Latitude", "I16", coef_a="0.01", unit="deg"),
        ),
    ),
    # --- Measurlogic (2 models from archived R23D map) ---
    ExpansionProfileSpec(
        "Measurlogic",
        "DTS_AC_Series",
        "MET",
        "sources/Measurlogic/Measurlogic-DTS-Modbus-Map-R23D-1.pdf",
        "e6c1b36d09f52ce26f33011ef9a202110a3cdbb5b87d07d284b23715b06248af",
        750_077,
        "Measurlogic DTS 305/307/310 AC Energy Meter (0-based FC03 I32_W LO-HI)",
        (
            ExpansionPoint(
                11000, 3, "Voltage LN Phase 1", "I32_W", coef_a="0.1", unit="V", tag="U_AC_1"
            ),
            ExpansionPoint(
                11002, 3, "Voltage LN Phase 2", "I32_W", coef_a="0.1", unit="V", tag="U_AC_2"
            ),
            ExpansionPoint(
                11004, 3, "Voltage LN Phase 3", "I32_W", coef_a="0.1", unit="V", tag="U_AC_3"
            ),
            ExpansionPoint(
                11006, 3, "Voltage LN Average", "I32_W", coef_a="0.1", unit="V", tag="U_AC"
            ),
            ExpansionPoint(
                11008, 3, "Voltage LL Phase 1-2", "I32_W", coef_a="0.1", unit="V", tag="U_AC_L1L2"
            ),
            ExpansionPoint(
                11010, 3, "Voltage LL Phase 2-3", "I32_W", coef_a="0.1", unit="V", tag="U_AC_L2L3"
            ),
            ExpansionPoint(
                11012, 3, "Voltage LL Phase 3-1", "I32_W", coef_a="0.1", unit="V", tag="U_AC_L3L1"
            ),
            ExpansionPoint(
                11024, 3, "Current Phase 1", "I32_W", coef_a="0.001", unit="A", tag="I_AC_1"
            ),
            ExpansionPoint(
                11026, 3, "Current Phase 2", "I32_W", coef_a="0.001", unit="A", tag="I_AC_2"
            ),
            ExpansionPoint(
                11028, 3, "Current Phase 3", "I32_W", coef_a="0.001", unit="A", tag="I_AC_3"
            ),
            ExpansionPoint(
                11030, 3, "Current Average", "I32_W", coef_a="0.001", unit="A", tag="I_AC"
            ),
            ExpansionPoint(11048, 3, "Active Power Phase 1", "I32_W", unit="W", tag="P_AC_1"),
            ExpansionPoint(11050, 3, "Active Power Phase 2", "I32_W", unit="W", tag="P_AC_2"),
            ExpansionPoint(11052, 3, "Active Power Phase 3", "I32_W", unit="W", tag="P_AC_3"),
            ExpansionPoint(11054, 3, "Active Power Total", "I32_W", unit="W", tag="P_AC"),
            ExpansionPoint(11062, 3, "Reactive Power Total", "I32_W", unit="var", tag="Q_AC"),
            ExpansionPoint(11070, 3, "Apparent Power Total", "I32_W", unit="VA", tag="S_AC"),
            ExpansionPoint(
                11112, 3, "Line Frequency", "I32_W", coef_a="0.01", unit="Hz", tag="FREQ"
            ),
            ExpansionPoint(14006, 3, "Active Energy Total", "I32_W", unit="Wh", tag="E_TOT"),
            ExpansionPoint(14014, 3, "Apparent Energy Total", "I32_W", unit="VAh"),
            ExpansionPoint(14022, 3, "Reactive Energy Total", "I32_W", unit="varh"),
            ExpansionPoint(
                14024, 3, "Active Energy Total Imported", "I32_W", unit="Wh", tag="E_IMP"
            ),
            ExpansionPoint(
                14026, 3, "Active Energy Total Exported", "I32_W", unit="Wh", tag="E_EXP"
            ),
        ),
    ),
    ExpansionProfileSpec(
        "Measurlogic",
        "DTS_DC_Series",
        "MET",
        "sources/Measurlogic/Measurlogic-DTS-Modbus-Map-R23D-1.pdf",
        "e6c1b36d09f52ce26f33011ef9a202110a3cdbb5b87d07d284b23715b06248af",
        750_077,
        "Measurlogic DTS DC3 Energy Sub-Meter (0-based FC03 I32_W LO-HI)",
        (
            ExpansionPoint(11000, 3, "DC Voltage", "I32_W", coef_a="0.1", unit="V", tag="U_DC"),
            ExpansionPoint(11024, 3, "DC Current Ch 1", "I32_W", coef_a="0.001", unit="A"),
            ExpansionPoint(11026, 3, "DC Current Ch 2", "I32_W", coef_a="0.001", unit="A"),
            ExpansionPoint(11028, 3, "DC Current Ch 3", "I32_W", coef_a="0.001", unit="A"),
            ExpansionPoint(
                11032, 3, "DC Current Total", "I32_W", coef_a="0.001", unit="A", tag="I_DC"
            ),
            ExpansionPoint(11048, 3, "DC Power Ch 1", "I32_W", unit="W"),
            ExpansionPoint(11050, 3, "DC Power Ch 2", "I32_W", unit="W"),
            ExpansionPoint(11052, 3, "DC Power Ch 3", "I32_W", unit="W"),
            ExpansionPoint(11054, 3, "DC Power Total", "I32_W", unit="W", tag="P_DC"),
            ExpansionPoint(14006, 3, "DC Energy Total", "I32_W", unit="Wh", tag="E_TOT"),
            ExpansionPoint(14022, 3, "DC Amp-Hours Total", "I32_W", coef_a="0.001", unit="Ah"),
            ExpansionPoint(14024, 3, "DC Energy Imported", "I32_W", unit="Wh", tag="E_IMP"),
            ExpansionPoint(14026, 3, "DC Energy Exported", "I32_W", unit="Wh", tag="E_EXP"),
        ),
    ),
    # --- Morningstar (1 model from live-sourced v11 spec) ---
    ExpansionProfileSpec(
        "Morningstar",
        "SunSaver_MPPT",
        "OTH",
        "sources/Morningstar/Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf",
        "5fa76468db54265325cd046fadd31f6c54a5adf60dffb165f2bb4bba67f22064",
        281_868,
        "Morningstar SunSaver MPPT Solar Charge Controller (0-based FC03/FC04)",
        (
            ExpansionPoint(8, 3, "Battery Voltage", "U16", coef_a="0.003052", unit="V", tag="U_DC"),
            ExpansionPoint(9, 3, "Array Voltage", "U16", coef_a="0.003052", unit="V"),
            ExpansionPoint(10, 3, "Load Voltage", "U16", coef_a="0.003052", unit="V"),
            ExpansionPoint(
                11, 3, "Charging Current", "U16", coef_a="0.002416", unit="A", tag="I_DC"
            ),
            ExpansionPoint(12, 3, "Load Current", "U16", coef_a="0.002416", unit="A"),
            ExpansionPoint(13, 3, "Heatsink Temperature", "I16", unit="degC", tag="TEMP_INT"),
            ExpansionPoint(14, 3, "Battery Temperature", "I16", unit="degC"),
            ExpansionPoint(15, 3, "Ambient Temperature", "I16", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(17, 3, "Charge State", "U16", tag="STATE"),
            ExpansionPoint(18, 3, "Array Fault Bitfield", "U16"),
            ExpansionPoint(25, 3, "kWh Charge", "U16", coef_a="0.1", unit="kWh", tag="E_TOT"),
            ExpansionPoint(26, 3, "Load State", "U16"),
            ExpansionPoint(27, 3, "Load Fault Bitfield", "U16"),
            ExpansionPoint(
                39, 3, "Charge Output Power", "U16", coef_a="0.015099", unit="W", tag="P_DC"
            ),
        ),
    ),
    # --- Rayleigh Instruments (1 model from live-sourced RI-F400-C spec) ---
    ExpansionProfileSpec(
        "RayleighInstruments",
        "RI_F400_C",
        "MET",
        "sources/RayleighInstruments/RI-F400-C-COMM-V01.pdf",
        "c009dc6c1988e52190460bbf3207c95481e9f0cffc8c0b428d6c5f01640e3da9",
        550_208,
        "Rayleigh Instruments RI-F400-C Multifunction Energy Meter (0-based FC03 F32_W)",
        (
            ExpansionPoint(0, 3, "Voltage V1-N", "F32_W", unit="V", tag="U_AC_1"),
            ExpansionPoint(2, 3, "Voltage V2-N", "F32_W", unit="V", tag="U_AC_2"),
            ExpansionPoint(4, 3, "Voltage V3-N", "F32_W", unit="V", tag="U_AC_3"),
            ExpansionPoint(6, 3, "Average Voltage L-N", "F32_W", unit="V", tag="U_AC"),
            ExpansionPoint(8, 3, "Voltage V1-2", "F32_W", unit="V", tag="U_AC_L1L2"),
            ExpansionPoint(10, 3, "Voltage V2-3", "F32_W", unit="V", tag="U_AC_L2L3"),
            ExpansionPoint(12, 3, "Voltage V3-1", "F32_W", unit="V", tag="U_AC_L3L1"),
            ExpansionPoint(16, 3, "Current I1", "F32_W", unit="A", tag="I_AC_1"),
            ExpansionPoint(18, 3, "Current I2", "F32_W", unit="A", tag="I_AC_2"),
            ExpansionPoint(20, 3, "Current I3", "F32_W", unit="A", tag="I_AC_3"),
            ExpansionPoint(22, 3, "Average Current", "F32_W", unit="A", tag="I_AC"),
            ExpansionPoint(24, 3, "Active Power Phase 1", "F32_W", unit="kW", tag="P_AC_1"),
            ExpansionPoint(26, 3, "Active Power Phase 2", "F32_W", unit="kW", tag="P_AC_2"),
            ExpansionPoint(28, 3, "Active Power Phase 3", "F32_W", unit="kW", tag="P_AC_3"),
            ExpansionPoint(30, 3, "Apparent Power Phase 1", "F32_W", unit="kVA", tag="S_AC_1"),
            ExpansionPoint(32, 3, "Apparent Power Phase 2", "F32_W", unit="kVA", tag="S_AC_2"),
            ExpansionPoint(34, 3, "Apparent Power Phase 3", "F32_W", unit="kVA", tag="S_AC_3"),
            ExpansionPoint(36, 3, "Reactive Power Phase 1", "F32_W", unit="kvar", tag="Q_AC_1"),
            ExpansionPoint(38, 3, "Reactive Power Phase 2", "F32_W", unit="kvar", tag="Q_AC_2"),
            ExpansionPoint(40, 3, "Reactive Power Phase 3", "F32_W", unit="kvar", tag="Q_AC_3"),
            ExpansionPoint(42, 3, "Total Active Power", "F32_W", unit="kW", tag="P_AC"),
            ExpansionPoint(44, 3, "Total Apparent Power", "F32_W", unit="kVA", tag="S_AC"),
            ExpansionPoint(46, 3, "Total Reactive Power", "F32_W", unit="kvar", tag="Q_AC"),
            ExpansionPoint(54, 3, "Average Power Factor", "F32_W", tag="PF"),
            ExpansionPoint(56, 3, "Frequency", "F32_W", unit="Hz", tag="FREQ"),
            ExpansionPoint(58, 3, "Total Net Energy", "F32_W", unit="kWh", tag="E_TOT"),
            ExpansionPoint(96, 3, "Total Active Energy Imported", "F32_W", unit="kWh", tag="E_IMP"),
            ExpansionPoint(98, 3, "Total Active Energy Exported", "F32_W", unit="kWh", tag="E_EXP"),
            ExpansionPoint(122, 3, "Neutral Current", "F32_W", unit="A"),
        ),
    ),
    # --- Veris Industries (2 models from archived E50 manuals) ---
    ExpansionProfileSpec(
        "Veris",
        "E50B1_C2_C3",
        "MET",
        "sources/Veris/e50b1_cx_full_i0d2.pdf",
        "ea22c9f5af9d29c242f2f514cc2a5cd43a116426d405b637d444ab08e94aa6bd",
        1_604_422,
        "Veris E50B1/E50C2/E50C3 Compact Power & Energy Meter (FC03 F32 257..335)",
        (
            ExpansionPoint(257, 3, "Real Energy Consumption", "F32", unit="kWh", tag="E_TOT"),
            ExpansionPoint(261, 3, "Total Real Power", "F32", unit="kW", tag="P_AC"),
            ExpansionPoint(263, 3, "Total Reactive Power", "F32", unit="kvar", tag="Q_AC"),
            ExpansionPoint(265, 3, "Total Apparent Power", "F32", unit="kVA", tag="S_AC"),
            ExpansionPoint(267, 3, "Total Power Factor", "F32", tag="PF"),
            ExpansionPoint(313, 3, "Apparent Power Phase A", "F32", unit="kVA", tag="S_AC_1"),
            ExpansionPoint(315, 3, "Apparent Power Phase B", "F32", unit="kVA", tag="S_AC_2"),
            ExpansionPoint(317, 3, "Apparent Power Phase C", "F32", unit="kVA", tag="S_AC_3"),
            ExpansionPoint(319, 3, "Reactive Power Phase A", "F32", unit="kvar", tag="Q_AC_1"),
            ExpansionPoint(321, 3, "Reactive Power Phase B", "F32", unit="kvar", tag="Q_AC_2"),
            ExpansionPoint(323, 3, "Reactive Power Phase C", "F32", unit="kvar", tag="Q_AC_3"),
            ExpansionPoint(325, 3, "Total Real Power Present Demand", "F32", unit="kW"),
            ExpansionPoint(331, 3, "Total Real Power Max Demand", "F32", unit="kW"),
        ),
    ),
    ExpansionProfileSpec(
        "Veris",
        "E50C1A",
        "MET",
        "sources/Veris/e50c1a_full_i0e2.pdf",
        "be779dc86b5d94ad98ba63fffa302e1cf932b1a68e41d2865bc25239439f86fd",
        1_552_103,
        "Veris E50C1A Rope-CT Power & Energy Meter (FC03 F32 257..261)",
        (
            ExpansionPoint(257, 3, "Real Energy Consumption", "F32", unit="kWh", tag="E_TOT"),
            ExpansionPoint(261, 3, "Total Instantaneous Real Power", "F32", unit="kW", tag="P_AC"),
        ),
    ),
    # --- WattNode (1 model from live-sourced FW33 official XLS) ---
    ExpansionProfileSpec(
        "WattNode",
        "WND_WR_MB",
        "MET",
        "sources/WattNode/WND-Modbus-Register-List-FW33.xls",
        "9b335b60fa02b346890c04428c79726a7076c7fb769633f4b82b0264fae45b0b",
        87_040,
        "WattNode Wide-Range Modbus WND-WR-MB Power Meter (0-based FC03 F32)",
        (
            ExpansionPoint(1000, 3, "Total Net Energy", "F32", unit="kWh", tag="E_TOT"),
            ExpansionPoint(1002, 3, "Total Positive Energy", "F32", unit="kWh", tag="E_IMP"),
            ExpansionPoint(1008, 3, "Active Power Total", "F32", unit="W", tag="P_AC"),
            ExpansionPoint(1010, 3, "Active Power Phase 1", "F32", unit="W", tag="P_AC_1"),
            ExpansionPoint(1012, 3, "Active Power Phase 2", "F32", unit="W", tag="P_AC_2"),
            ExpansionPoint(1014, 3, "Active Power Phase 3", "F32", unit="W", tag="P_AC_3"),
            ExpansionPoint(1016, 3, "Voltage Avg L-N", "F32", unit="V", tag="U_AC"),
            ExpansionPoint(1018, 3, "Voltage Phase A-N", "F32", unit="V", tag="U_AC_1"),
            ExpansionPoint(1020, 3, "Voltage Phase B-N", "F32", unit="V", tag="U_AC_2"),
            ExpansionPoint(1022, 3, "Voltage Phase C-N", "F32", unit="V", tag="U_AC_3"),
            ExpansionPoint(1026, 3, "Voltage Phase A-B", "F32", unit="V", tag="U_AC_L1L2"),
            ExpansionPoint(1028, 3, "Voltage Phase B-C", "F32", unit="V", tag="U_AC_L2L3"),
            ExpansionPoint(1030, 3, "Voltage Phase C-A", "F32", unit="V", tag="U_AC_L3L1"),
            ExpansionPoint(1032, 3, "Line Frequency", "F32", unit="Hz", tag="FREQ"),
            ExpansionPoint(1112, 3, "Total Negative Energy", "F32", unit="kWh", tag="E_EXP"),
            ExpansionPoint(1138, 3, "Power Factor Average", "F32", tag="PF"),
            ExpansionPoint(1146, 3, "Reactive Power Total", "F32", unit="var", tag="Q_AC"),
            ExpansionPoint(1154, 3, "Apparent Power Total", "F32", unit="VA", tag="S_AC"),
            ExpansionPoint(1162, 3, "Current Phase 1", "F32", unit="A", tag="I_AC_1"),
            ExpansionPoint(1164, 3, "Current Phase 2", "F32", unit="A", tag="I_AC_2"),
            ExpansionPoint(1166, 3, "Current Phase 3", "F32", unit="A", tag="I_AC_3"),
        ),
    ),
    # --- E+E Elektronik (5 models from archived official manuals) ---
    ExpansionProfileSpec(
        "EE_Elektronik",
        "EE071",
        "SEN",
        "sources/EE_Elektronik/EE071.pdf",
        "5c17a0210784f1f8eada1f0c81b181b5f0deaf4122c5b0224bcafb9a993c02de",
        603_371,
        "E+E Elektronik EE071 Humidity & Temperature Probe (0-based FC04 F32_W)",
        (
            ExpansionPoint(25, 4, "Temperature", "F32_W", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(29, 4, "Relative Humidity", "F32_W", unit="%", tag="HUMIDITY"),
            ExpansionPoint(31, 4, "Absolute Humidity", "F32_W", unit="g/m3"),
            ExpansionPoint(33, 4, "Dew Point", "F32_W", unit="degC"),
            ExpansionPoint(37, 4, "Mixing Ratio", "F32_W", unit="g/kg"),
        ),
    ),
    ExpansionProfileSpec(
        "EE_Elektronik",
        "EE160",
        "SEN",
        "sources/EE_Elektronik/EE160.pdf",
        "236f2b624b3801f0275f81cbfe3e9b6d067c784f6db80c4f8dd1e66cc2d32adb",
        5_992_853,
        "E+E Elektronik EE160 Humidity & Temperature Sensor (0-based FC03 F32_W)",
        (
            ExpansionPoint(25, 3, "Temperature", "F32_W", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(27, 3, "Relative Humidity", "F32_W", unit="%", tag="HUMIDITY"),
        ),
    ),
    ExpansionProfileSpec(
        "EE_Elektronik",
        "EE650",
        "SEN",
        "sources/EE_Elektronik/EE650.pdf",
        "1f4dae9612c0bc6f365c90bbe327130806b362b95ba16741c6a745c599d82edd",
        3_139_758,
        "E+E Elektronik EE650 Air Velocity & Temperature Sensor (0-based FC03 F32_W)",
        (
            ExpansionPoint(1002, 3, "Temperature", "F32_W", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(1040, 3, "Air Velocity", "F32_W", unit="m/s", tag="WIND_SPEED"),
        ),
    ),
    ExpansionProfileSpec(
        "EE_Elektronik",
        "EE800",
        "SEN",
        "sources/EE_Elektronik/EE800.pdf",
        "1ffe80dbe58328a96bd5aa38be66a6eecbc874418fae06719f675a25668835f9",
        2_140_794,
        "E+E Elektronik EE800 CO2, Humidity & Temperature Sensor (0-based FC03 F32_W)",
        (
            ExpansionPoint(25, 3, "Temperature", "F32_W", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(27, 3, "Relative Humidity", "F32_W", unit="%", tag="HUMIDITY"),
            ExpansionPoint(29, 3, "Water Vapour Partial Pressure", "F32_W", unit="mbar"),
            ExpansionPoint(31, 3, "Dew Point Temperature", "F32_W", unit="degC"),
            ExpansionPoint(35, 3, "Absolute Humidity", "F32_W", unit="g/m3"),
            ExpansionPoint(37, 3, "Mixing Ratio", "F32_W", unit="g/kg"),
            ExpansionPoint(39, 3, "Specific Enthalpy", "F32_W", unit="kJ/kg"),
            ExpansionPoint(41, 3, "Frost Point Temperature", "F32_W", unit="degC"),
            ExpansionPoint(47, 3, "CO2 Concentration", "F32_W", unit="ppm"),
        ),
    ),
    ExpansionProfileSpec(
        "EE_Elektronik",
        "EE872",
        "SEN",
        "sources/EE_Elektronik/EE872.pdf",
        "f1215f57a1985e6a623abcab5a2bedffbf58d1d8e889e171192a92ef1fef7688",
        2_857_165,
        "E+E Elektronik EE872 Modular CO2/RH/T/Pressure Probe (0-based FC03 F32_W)",
        (
            ExpansionPoint(1002, 3, "Temperature", "F32_W", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(1020, 3, "Relative Humidity", "F32_W", unit="%", tag="HUMIDITY"),
            ExpansionPoint(1060, 3, "CO2 Average", "F32_W", unit="ppm"),
            ExpansionPoint(1104, 3, "Dew Point Temperature", "F32_W", unit="degC"),
            ExpansionPoint(1200, 3, "Atmospheric Pressure", "F32_W", unit="mbar", tag="PRESSURE"),
        ),
    ),
    # --- Accuenergy (1 model from live-sourced Acuvim II V3 Modbus Map XLSX) ---
    ExpansionProfileSpec(
        "Accuenergy",
        "Acuvim_II_V3",
        "MET",
        "sources/Accuenergy/Acuvim-II-V3-Modbus-Map.xlsx",
        "165e0979dc26323bde4ceef824fb034677e5b806bef089d01add1e4a02524f02",
        477_996,
        "Accuenergy Acuvim II V3 Power & Energy Meter (0-based FC03 F32/U32)",
        (
            ExpansionPoint(16384, 3, "Frequency", "F32", unit="Hz", tag="FREQ"),
            ExpansionPoint(16386, 3, "Phase A Line-Neutral Voltage", "F32", unit="V", tag="U_AC_1"),
            ExpansionPoint(16388, 3, "Phase B Line-Neutral Voltage", "F32", unit="V", tag="U_AC_2"),
            ExpansionPoint(16390, 3, "Phase C Line-Neutral Voltage", "F32", unit="V", tag="U_AC_3"),
            ExpansionPoint(16392, 3, "Average Line-Neutral Voltage", "F32", unit="V", tag="U_AC"),
            ExpansionPoint(16394, 3, "Line Voltage AB", "F32", unit="V", tag="U_AC_L1L2"),
            ExpansionPoint(16396, 3, "Line Voltage BC", "F32", unit="V", tag="U_AC_L2L3"),
            ExpansionPoint(16398, 3, "Line Voltage CA", "F32", unit="V", tag="U_AC_L3L1"),
            ExpansionPoint(16400, 3, "Average Line Voltage", "F32", unit="V"),
            ExpansionPoint(16402, 3, "Phase A Current", "F32", unit="A", tag="I_AC_1"),
            ExpansionPoint(16404, 3, "Phase B Current", "F32", unit="A", tag="I_AC_2"),
            ExpansionPoint(16406, 3, "Phase C Current", "F32", unit="A", tag="I_AC_3"),
            ExpansionPoint(16408, 3, "Average Phase Current", "F32", unit="A", tag="I_AC"),
            ExpansionPoint(16410, 3, "Neutral Current", "F32", unit="A", tag="I_N"),
            ExpansionPoint(
                16412, 3, "Phase A Active Power", "F32", coef_a="0.001", unit="kW", tag="P_AC_1"
            ),
            ExpansionPoint(
                16414, 3, "Phase B Active Power", "F32", coef_a="0.001", unit="kW", tag="P_AC_2"
            ),
            ExpansionPoint(
                16416, 3, "Phase C Active Power", "F32", coef_a="0.001", unit="kW", tag="P_AC_3"
            ),
            ExpansionPoint(
                16418, 3, "Total Active Power", "F32", coef_a="0.001", unit="kW", tag="P_AC"
            ),
            ExpansionPoint(
                16420, 3, "Phase A Reactive Power", "F32", coef_a="0.001", unit="kvar", tag="Q_AC_1"
            ),
            ExpansionPoint(
                16422, 3, "Phase B Reactive Power", "F32", coef_a="0.001", unit="kvar", tag="Q_AC_2"
            ),
            ExpansionPoint(
                16424, 3, "Phase C Reactive Power", "F32", coef_a="0.001", unit="kvar", tag="Q_AC_3"
            ),
            ExpansionPoint(
                16426, 3, "Total Reactive Power", "F32", coef_a="0.001", unit="kvar", tag="Q_AC"
            ),
            ExpansionPoint(
                16428, 3, "Phase A Apparent Power", "F32", coef_a="0.001", unit="kVA", tag="S_AC_1"
            ),
            ExpansionPoint(
                16430, 3, "Phase B Apparent Power", "F32", coef_a="0.001", unit="kVA", tag="S_AC_2"
            ),
            ExpansionPoint(
                16432, 3, "Phase C Apparent Power", "F32", coef_a="0.001", unit="kVA", tag="S_AC_3"
            ),
            ExpansionPoint(
                16434, 3, "Total Apparent Power", "F32", coef_a="0.001", unit="kVA", tag="S_AC"
            ),
            ExpansionPoint(16436, 3, "Phase A Power Factor", "F32", tag="PF_1"),
            ExpansionPoint(16438, 3, "Phase B Power Factor", "F32", tag="PF_2"),
            ExpansionPoint(16440, 3, "Phase C Power Factor", "F32", tag="PF_3"),
            ExpansionPoint(16442, 3, "Total Power Factor", "F32", tag="PF"),
            ExpansionPoint(16450, 3, "Active Power Demand", "F32", coef_a="0.001", unit="kW"),
            ExpansionPoint(16452, 3, "Reactive Power Demand", "F32", coef_a="0.001", unit="kvar"),
            ExpansionPoint(16454, 3, "Apparent Power Demand", "F32", coef_a="0.001", unit="kVA"),
            ExpansionPoint(
                16456, 3, "Import Active Energy", "U32", coef_a="0.1", unit="kWh", tag="E_IMP"
            ),
            ExpansionPoint(
                16458, 3, "Export Active Energy", "U32", coef_a="0.1", unit="kWh", tag="E_EXP"
            ),
            ExpansionPoint(16460, 3, "Import Reactive Energy", "U32", coef_a="0.1", unit="kvarh"),
            ExpansionPoint(16462, 3, "Export Reactive Energy", "U32", coef_a="0.1", unit="kvarh"),
            ExpansionPoint(
                16464, 3, "Total Active Energy", "U32", coef_a="0.1", unit="kWh", tag="E_TOT"
            ),
            ExpansionPoint(16466, 3, "Net Active Energy", "I32", coef_a="0.1", unit="kWh"),
            ExpansionPoint(16468, 3, "Total Reactive Energy", "U32", coef_a="0.1", unit="kvarh"),
            ExpansionPoint(16472, 3, "Total Apparent Energy", "U32", coef_a="0.1", unit="kVAh"),
        ),
    ),
    # --- ChauvinArnoux (1 model from live-sourced ULYS MD100-M Ed02 manual) ---
    ExpansionProfileSpec(
        "ChauvinArnoux",
        "ULYS_MD100_M",
        "MET",
        "sources/ChauvinArnoux/ULYS_MD100-M_Manual.pdf",
        "d3499505f7726a851f777a86897c30c2ee2e9424513adc1269dede0231af7977",
        2_291_554,
        "Chauvin Arnoux ULYS MD100-M Energy Meter (0-based hex PDU FC03 Float ABCD)",
        (
            ExpansionPoint(0x4015, 3, "Error Code", "I16"),
            ExpansionPoint(0x4017, 3, "Present Quadrant", "I16"),
            ExpansionPoint(0x401D, 3, "Active Status Word", "U32", tag="STATUS"),
            ExpansionPoint(0x5000, 3, "Voltage", "F32", unit="V", tag="U_AC"),
            ExpansionPoint(0x5008, 3, "Grid Frequency", "F32", unit="Hz", tag="FREQ"),
            ExpansionPoint(0x500A, 3, "Current", "F32", unit="A", tag="I_AC"),
            ExpansionPoint(0x5012, 3, "Total Active Power", "F32", unit="kW", tag="P_AC"),
            ExpansionPoint(0x501A, 3, "Total Reactive Power", "F32", unit="kvar", tag="Q_AC"),
            ExpansionPoint(0x5022, 3, "Total Apparent Power", "F32", unit="kVA", tag="S_AC"),
            ExpansionPoint(0x502A, 3, "Power Factor", "F32", tag="PF"),
            ExpansionPoint(0x6000, 3, "Total Active Energy", "F32", unit="kWh", tag="E_TOT"),
            ExpansionPoint(0x600C, 3, "Forward Active Energy", "F32", unit="kWh", tag="E_IMP"),
            ExpansionPoint(0x6018, 3, "Reverse Active Energy", "F32", unit="kWh", tag="E_EXP"),
            ExpansionPoint(0x6024, 3, "Total Reactive Energy", "F32", unit="kvarh"),
            ExpansionPoint(0x6030, 3, "Forward Reactive Energy", "F32", unit="kvarh"),
            ExpansionPoint(0x603C, 3, "Reverse Reactive Energy", "F32", unit="kvarh"),
            ExpansionPoint(0x6049, 3, "Resettable Day Energy Counter", "F32", unit="kWh"),
        ),
    ),
    # --- Finder (1 3-phase model family from live-sourced 7E Modbus protocol manual) ---
    ExpansionProfileSpec(
        "Finder",
        "7E_78_86",
        "MET",
        "sources/Finder/PRT_Modbus_7E_64_68_78_86EN.pdf",
        "2080406a36145d4e01d5f917367215add03ab5d89e25e83b8e4e3c9b358b47b7",
        1_113_799,
        "Finder 7E.78 / 7E.86 3-Phase Energy Counter (0-based IEEE F32 FC03/FC04)",
        (
            ExpansionPoint(0x1000, 3, "Phase 1-N Voltage", "F32", unit="V", tag="U_AC_1"),
            ExpansionPoint(0x1002, 3, "Phase 2-N Voltage", "F32", unit="V", tag="U_AC_2"),
            ExpansionPoint(0x1004, 3, "Phase 3-N Voltage", "F32", unit="V", tag="U_AC_3"),
            ExpansionPoint(0x1006, 3, "Line 1-2 Voltage", "F32", unit="V", tag="U_AC_L1L2"),
            ExpansionPoint(0x1008, 3, "Line 2-3 Voltage", "F32", unit="V", tag="U_AC_L2L3"),
            ExpansionPoint(0x100A, 3, "Line 3-1 Voltage", "F32", unit="V", tag="U_AC_L3L1"),
            ExpansionPoint(0x100C, 3, "System Voltage", "F32", unit="V", tag="U_AC"),
            ExpansionPoint(0x100E, 3, "Phase 1 Current", "F32", unit="A", tag="I_AC_1"),
            ExpansionPoint(0x1010, 3, "Phase 2 Current", "F32", unit="A", tag="I_AC_2"),
            ExpansionPoint(0x1012, 3, "Phase 3 Current", "F32", unit="A", tag="I_AC_3"),
            ExpansionPoint(0x1014, 3, "Neutral Current", "F32", unit="A", tag="I_N"),
            ExpansionPoint(0x1016, 3, "System Current", "F32", unit="A", tag="I_AC"),
            ExpansionPoint(0x1018, 3, "Phase 1 Power Factor", "F32", tag="PF_1"),
            ExpansionPoint(0x101A, 3, "Phase 2 Power Factor", "F32", tag="PF_2"),
            ExpansionPoint(0x101C, 3, "Phase 3 Power Factor", "F32", tag="PF_3"),
            ExpansionPoint(0x101E, 3, "System Power Factor", "F32", tag="PF"),
            ExpansionPoint(0x1020, 3, "Phase 1 Active Power", "F32", unit="W", tag="P_AC_1"),
            ExpansionPoint(0x1022, 3, "Phase 2 Active Power", "F32", unit="W", tag="P_AC_2"),
            ExpansionPoint(0x1024, 3, "Phase 3 Active Power", "F32", unit="W", tag="P_AC_3"),
            ExpansionPoint(0x1026, 3, "System Active Power", "F32", unit="W", tag="P_AC"),
            ExpansionPoint(0x1028, 3, "Phase 1 Apparent Power", "F32", unit="VA", tag="S_AC_1"),
            ExpansionPoint(0x102A, 3, "Phase 2 Apparent Power", "F32", unit="VA", tag="S_AC_2"),
            ExpansionPoint(0x102C, 3, "Phase 3 Apparent Power", "F32", unit="VA", tag="S_AC_3"),
            ExpansionPoint(0x102E, 3, "System Apparent Power", "F32", unit="VA", tag="S_AC"),
            ExpansionPoint(0x1030, 3, "Phase 1 Reactive Power", "F32", unit="var", tag="Q_AC_1"),
            ExpansionPoint(0x1032, 3, "Phase 2 Reactive Power", "F32", unit="var", tag="Q_AC_2"),
            ExpansionPoint(0x1034, 3, "Phase 3 Reactive Power", "F32", unit="var", tag="Q_AC_3"),
            ExpansionPoint(0x1036, 3, "System Reactive Power", "F32", unit="var", tag="Q_AC"),
            ExpansionPoint(0x1038, 3, "Frequency", "F32", unit="Hz", tag="FREQ"),
            ExpansionPoint(0x1100, 3, "Phase 1 Import Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x1102, 3, "Phase 2 Import Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x1104, 3, "Phase 3 Import Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x1106, 3, "System Import Active Energy", "F32", unit="Wh", tag="E_IMP"),
            ExpansionPoint(0x1108, 3, "Phase 1 Export Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x110A, 3, "Phase 2 Export Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x110C, 3, "Phase 3 Export Active Energy", "F32", unit="Wh"),
            ExpansionPoint(0x110E, 3, "System Export Active Energy", "F32", unit="Wh", tag="E_EXP"),
            ExpansionPoint(0x1136, 3, "System Import Lagging Reactive Energy", "F32", unit="varh"),
            ExpansionPoint(0x113E, 3, "System Export Lagging Reactive Energy", "F32", unit="varh"),
        ),
    ),
    # --- Morningstar (1 additional model from live-sourced TriStar MPPT v11 spec) ---
    ExpansionProfileSpec(
        "Morningstar",
        "TriStar_MPPT",
        "OTH",
        "sources/Morningstar/TriStar_MPPT_Modbus_Specification.pdf",
        "175cffda01cb215999fec2bdd6a7d96350246071033f57f0424795c86614efe4",
        259_038,
        "Morningstar TriStar MPPT Solar Charge Controller (0-based FC03/FC04 fixed-scale)",
        (
            ExpansionPoint(4, 3, "Software Version", "U16"),
            ExpansionPoint(30, 3, "12V Supply Voltage", "I16", coef_a="0.000568", unit="V"),
            ExpansionPoint(35, 3, "Heatsink Temperature", "I16", unit="degC", tag="TEMP_INT"),
            ExpansionPoint(36, 3, "RTS Battery Temperature", "I16", unit="degC", tag="TEMP_AMB"),
            ExpansionPoint(37, 3, "Battery Regulation Temperature", "I16", unit="degC"),
            ExpansionPoint(44, 3, "Controller Faults Bitfield", "U16"),
            ExpansionPoint(46, 3, "Alarm Bitfield", "U32"),
            ExpansionPoint(50, 3, "Charge State", "U16", tag="STATE"),
            ExpansionPoint(52, 3, "Ah Charge Resettable", "U32", coef_a="0.1", unit="Ah"),
            ExpansionPoint(54, 3, "Ah Charge Total", "U32", coef_a="0.1", unit="Ah"),
            ExpansionPoint(56, 3, "kWh Charge Resettable", "U16", unit="kWh"),
            ExpansionPoint(57, 3, "kWh Charge Total", "U16", unit="kWh", tag="E_TOT"),
            ExpansionPoint(67, 3, "Ah Charge Daily", "U16", coef_a="0.1", unit="Ah"),
            ExpansionPoint(68, 3, "Wh Charge Daily", "U16", unit="Wh"),
            ExpansionPoint(71, 3, "Min Daily Battery Temperature", "I16", unit="degC"),
            ExpansionPoint(72, 3, "Max Daily Battery Temperature", "I16", unit="degC"),
            ExpansionPoint(73, 3, "Daily Faults Bitfield", "U16"),
            ExpansionPoint(77, 3, "Daily Absorption Time", "U16", unit="s"),
            ExpansionPoint(78, 3, "Daily Equalize Time", "U16", unit="s"),
            ExpansionPoint(79, 3, "Daily Float Time", "U16", unit="s"),
        ),
    ),
)


class GlobalExpansionEngine:
    """Deterministic generator for verified Waves 1-3 equipment definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        category_map = {
            "INV": "Inverter",
            "MET": "Meter",
            "SEN": "Sensor",
            "BAT": "Battery",
            "OTH": "Other",
        }

        for spec in GLOBAL_EXPANSION_SPECS:
            src_path = self.root / spec.source_rel
            if not src_path.is_file():
                raise FileNotFoundError(f"Missing archived source: {src_path}")
            src_bytes = src_path.read_bytes()
            actual_sha = hashlib.sha256(src_bytes).hexdigest()
            if spec.source_sha256 and actual_sha != spec.source_sha256:
                raise ValueError(f"SHA-256 mismatch for {spec.source_rel}: {actual_sha}")
            if spec.source_bytes and len(src_bytes) != spec.source_bytes:
                raise ValueError(f"Byte-length mismatch for {spec.source_rel}: {len(src_bytes)}")

            rows: list[dict[str, Any]] = [
                {
                    "Info1": str(pt.fc),
                    "Info2": str(pt.address),
                    "Info3": pt.dtype,
                    "Info4": "",
                    "Name": pt.name,
                    "Tag": pt.tag,
                    "CoefA": pt.coef_a,
                    "CoefB": pt.coef_b,
                    "Unit": pt.unit,
                    "Action": pt.action,
                }
                for pt in spec.points
            ]
            cfg = CSVHeaderConfig(
                manufacturer=spec.vendor,
                model=spec.range_name,
                protocol="Modbus",
                category=category_map.get(spec.eq_type, "Other"),
            )
            range_dir = target_root / spec.vendor / spec.range_name
            sunpm_dir = range_dir / "WebdynSunPM"
            sun_dir = range_dir / "WebdynSun"
            sunpm_dir.mkdir(parents=True, exist_ok=True)
            sun_dir.mkdir(parents=True, exist_ok=True)

            csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
            csv_path = sunpm_dir / csv_name
            with TemporaryDirectory() as tmp_dir:
                tmp_csv = Path(tmp_dir) / csv_name
                if not gen.write_output_csv(tmp_csv, rows, config=cfg, validation_strict=True):
                    raise ValueError(f"Strict CSV validation failed for {csv_name}")
                with staged_bytes_output(str(csv_path)) as fp:
                    fp.write(tmp_csv.read_bytes())

            versions_path = range_dir / "VERSIONS.json"
            versions_payload = {
                "schema_version": "1.0",
                "manufacturer": spec.vendor,
                "range": spec.range_name,
                "sources": [
                    {
                        "filename": src_path.name,
                        "size_bytes": len(src_bytes),
                        "sha256": actual_sha,
                    }
                ],
                "description": spec.description,
            }
            with staged_text_output(str(versions_path)) as fp:
                fp.write(json.dumps(versions_payload, indent=2) + "\n")

            ini_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.ini"
            ini_path = sun_dir / ini_name
            with TemporaryDirectory() as tmp_ini_dir:
                tmp_ini = Path(tmp_ini_dir) / ini_name
                ok, skipped = convert_sunpm_csv_to_webdynsun_ini(csv_path, tmp_ini)
                if not ok or skipped:
                    raise ValueError(f"Companion INI generation failed for {ini_name}: {skipped}")
                with staged_bytes_output(str(ini_path)) as fp:
                    fp.write(tmp_ini.read_bytes())

            update_range_versions(range_dir)
            generated[f"{spec.vendor}/{spec.range_name}"] = csv_path
        return generated


__all__ = [
    "GLOBAL_EXPANSION_SPECS",
    "ExpansionPoint",
    "ExpansionProfileSpec",
    "GlobalExpansionEngine",
]
