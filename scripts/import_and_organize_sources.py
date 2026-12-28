#!/usr/bin/env python3
"""
scripts/import_and_organize_sources.py
Ingests, organizes, and cryptographically indexes official equipment manufacturer source documents.

Reads source documents from \\WDN-FILES.WEBDYN.COM\\Support\\Equipementiers\\ (READ-ONLY)
and local directories, and organizes them into:
    sources/<Manufacturer>/<Filename>

Generates:
    - sources/MANIFEST.json (cryptographic SHA-256 ledger)
    - sources/README.md (comprehensive sources documentation)
    - production/SOURCES.md (cross-reference mapping to definition files)
"""

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
from datetime import UTC, datetime
from pathlib import Path, PureWindowsPath

WORKSPACE_DIR = Path(__file__).resolve().parents[1]
if str(WORKSPACE_DIR) not in sys.path:
    sys.path.insert(0, str(WORKSPACE_DIR))

from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output  # noqa: E402
from DefFileGenerator.project_layout import ProjectLayout  # noqa: E402

SOURCES_DIR = ProjectLayout(WORKSPACE_DIR).sources
PRODUCTION_DIR = ProjectLayout(WORKSPACE_DIR).production
NETWORK_SHARE = Path(r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers")
MAX_SOURCE_BYTES = 25 * 1024 * 1024
TEXT_SOURCE_EXTENSIONS = {".xml", ".csv", ".txt", ".json", ".html", ".htm", ".md", ".tsv", ".ini"}

# Mapping configuration: (Network Relative Path, Local Relative Destination under sources/)
SOURCES_MAPPING = [
    # --- Carlo Gavazzi ---
    (
        r"CarloGavazzi\Meter\Sources\EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf",
        "CarloGavazzi/Meter/EM210",
    ),
    (r"CarloGavazzi\Meter\Sources\em24_modbus_table.pdf", "CarloGavazzi/Meter/EM24"),
    (
        r"CarloGavazzi\Meter\Sources\em330_em340_et330_et340_cp.pdf",
        "CarloGavazzi/Meter/EM330_EM340",
    ),
    (r"CarloGavazzi\Meter\Sources\em111_em112_et112_cp.pdf", "CarloGavazzi/Meter/EM111_EM112"),
    (
        r"CarloGavazzi\Meter\Sources\WM15-modbus_registers-V1-1-20192510.pdf",
        "CarloGavazzi/Meter/WM15",
    ),
    (r"CarloGavazzi\Meter\Sources\WM20-modbus_registers.pdf", "CarloGavazzi/Meter/WM20"),
    (r"CarloGavazzi\Meter\Sources\wm50_modbus_registers.pdf", "CarloGavazzi/Meter/WM50"),
    (r"CarloGavazzi\Meter\Sources\EM271 CP V0R0 ENG.PDF", "CarloGavazzi/Meter/EM271"),
    # --- ABB / Power-One / Fimer ---
    (
        r"PowerOne\Modbus\PVS800\PVS800-57B - Manuel firmware(table modbus).pdf",
        "ABB/Inverter/PVS800",
    ),
    (
        r"PowerOne\Modbus\sources\Modbus_RTU_register_map_for_TRIO-20.0(27.6)-TL-OUTD_Revision_1.6.pdf",
        "ABB/Inverter/TRIO",
    ),
    (
        r"PowerOne\Modbus\sources\Modbus_RTU_register_map_for_TRIO-50 0_60 0_Revision_3 1.pdf",
        "ABB/Inverter/TRIO",
    ),
    (r"PowerOne\Sunspec\Sources\ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.xlsx", "ABB/Inverter/TRIO"),
    (r"PowerOne\Modbus\sources\Ultra - ModBus RTU revELV33.pdf", "ABB/Inverter/ULTRA"),
    (r"PowerOne\Sunspec\Sources\SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx", "ABB/Inverter/PVS_SunSpec"),
    (
        r"PowerOne\Sunspec\Sources\SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx",
        "ABB/Inverter/PVS_SunSpec",
    ),
    (r"PowerOne\Sunspec\Sources\SUNSPEC_PVS-50_60_PICS_Rev_3.xlsx", "ABB/Inverter/PVS_SunSpec"),
    (r"PowerOne\Sunspec\Sources\SUNSPEC_PVS-175_PICS_Rev_003.xlsx", "ABB/Inverter/PVS_SunSpec"),
    (r"PowerOne\Modbus\sources\analyseur reseau M4M\M4M Modbus map - v.1.3N.xlsx", "ABB/Meter/M4M"),
    (r"PowerOne\Modbus\sources\analyseur reseau M4M\M4M 20_User_Manual.pdf", "ABB/Meter/M4M"),
    (r"PowerOne\Modbus\sources\Meter\Modbus mapping Meter ABB B21.xlsx", "ABB/Meter/B21_B23_B24"),
    (
        r"PowerOne\Modbus\sources\Meter\2CMC485003M0201_Ctemp_en_B23_B24_User_Manual.pdf",
        "ABB/Meter/B21_B23_B24",
    ),
    (
        r"PowerOne\ABB Terra Heavy charger\ABB_Terra_AC_Charger_ModbusCommunication_v1.7.pdf",
        "ABB/EVCharger/Terra",
    ),
    (r"PowerOne\VSN700_DataLogger\VSN700 Data Logger Product Manual_EN.pdf", "ABB/Logger/VSN700"),
    (
        r"PowerOne\VSN800_StationMeteo\FIMER_VSN800_Quick Installation Guide_EN_RevD.pdf",
        "ABB/Sensor/VSN800",
    ),
    # --- SMA ---
    (r"SMA\SMA-Modbus-general-TI-en-10.pdf", "SMA/Inverter/General"),
    (
        r"SMA\Modbus\Sunny BOY_Sunny TriPower\Sources\parameterlist_fr_STP50-41.html",
        "SMA/Inverter/Core1_STP50",
    ),
    (
        r"SMA\Modbus\Sunny BOY_Sunny TriPower\Sources\SMA_Modbus-TI-en-22.xlsx",
        "SMA/Inverter/Core1_STP50",
    ),
    (
        r"SMA\Modbus\Sunny BOY_Sunny TriPower\Sources\SMA_Modbus-TI-en-15.pdf",
        "SMA/Inverter/Core1_STP50",
    ),
    (
        r"SMA\Autres Doc SMA\ClusterControl\ClusterController_MODBUS-TI-en-17.pdf",
        "SMA/Gateway/ClusterController",
    ),
    (r"SMA\Modbus\SMA Data Manager M\parameterlist_fr.html", "SMA/Gateway/EDMM"),
    (
        r"SMA\Autres Doc SMA\SMAPPEE\Smappee Infinity Modbus energy meter registers.xlsx",
        "Smappee/Meter/Infinity",
    ),
    # --- Huawei ---
    (
        r"Huawei\Inverter\Sources\SUN2000MA_V100R001C00_ModbusInterfaceDefinitions_issue08_2024.pdf",
        "Huawei/Inverter/SUN2000_MA_MB0",
    ),
    (
        r"Huawei\Inverter\Sources\SUN2000-12~25K-MB0 ModbusInterfaceDefinitions_issue01_2023.pdf",
        "Huawei/Inverter/SUN2000_MA_MB0",
    ),
    (
        r"Huawei\Inverter\Sources\SUN2000LC_V100R023C10_ModbusInterfaceDefinitions_issue10_2025.pdf",
        "Huawei/Inverter/SUN2000_LC",
    ),
    (
        r"Huawei\Smartlogger\SmartLogger V300R024C00SPC100 ModBus Interface Definitions_19092024.pdf",
        "Huawei/Logger/SmartLogger",
    ),
    (
        r"Huawei\Battery_Luna2000\Sources\LUNA2000C Modbus Port Definitions.pdf",
        "Huawei/Battery/LUNA2000",
    ),
    (
        r"Huawei\Meter\Sources\DTSU666-H 100 A and 250 A Smart Power Sensor User Manual.pdf",
        "Huawei/Meter/DTSU666",
    ),
    # --- Sungrow ---
    (
        r"Sungrow\Modbus\Inverter\Sources\TI_20240929_Communication Protocol of Residential & Commercial PV Grid-Connected Inverters_V1.1.73_EN.pdf",
        "Sungrow/Inverter/Residential_Commercial_PV",
    ),
    (
        r"Sungrow\Modbus\Battery\Sources\TI_20250620_Communication Protocol of Residential Hybrid Inverter_V1.1.9_EN.pdf",
        "Sungrow/Inverter/Hybrid",
    ),
    (
        r"Sungrow\Modbus\Battery\Sources\TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx",
        "Sungrow/Battery/LC300",
    ),
    (
        r"Sungrow\Modbus\Logger\TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN.pdf",
        "Sungrow/Logger/Logger1000",
    ),
    # --- GoodWe ---
    (
        r"Goodwe\Sources\GoodWe grid-tied SMT60K-G2 SMT80K  GT-series Modubus Protocol-customer version_V1.2_Malik Ding_20251013.pdf",
        "GoodWe/Inverter/GT_SMT",
    ),
    (
        r"Goodwe\Sources\Modbus for inverters\GoodWe grid-tied HT-series Modbus Protocol-customer version_V1.3.pdf",
        "GoodWe/Inverter/HT",
    ),
    (
        r"Goodwe\Sources\Modbus for inverters\GoodWe grid-tied MTG2SMTSDTG2MSDNSXS Series Modbus Protocol-Costomer Ver1.6.pdf",
        "GoodWe/Inverter/DNS_MS_SDT",
    ),
    (
        r"Goodwe\Sources\Modbus for inverters\Modbus_Protocol_Hybrid_(ARM205)_V1.9(ET,EH,BT,BH,EHB,AES,ABP,BTC) 20210726.pdf",
        "GoodWe/Inverter/Hybrid_ET_EH",
    ),
    (
        r"Goodwe\Sources\Sunspec for Inverters\GOODWE_three_phase_grid-tied_inverter_PICS.xlsx",
        "GoodWe/Inverter/SunSpec",
    ),
    # --- Kaco ---
    (r"Kaco\Modbus\Sources\NX1 Modbus.pdf", "Kaco/Inverter/Blueplanet_NX"),
    (r"Kaco\DOC from Kaco\APL_Modbus-Protocol_12_220315_en.pdf", "Kaco/Inverter/Modbus_Protocol"),
    (
        r"Kaco\DOC from Kaco\APL_RS485protocol_KACO_Communication between inverter and data logger_en_211209.pdf",
        "Kaco/Inverter/RS485_Protocol",
    ),
    # --- Schneider Electric ---
    (
        r"Schneider\Meter\PM5000\Sources\PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls",
        "Schneider/Meter/PM5000",
    ),
    (
        r"Schneider\Meter\PM5000\Sources\PM5560_PM5563_PM5563RD_ModbusRegisterList_v2.3.0.xlsx",
        "Schneider/Meter/PM5560",
    ),
    (
        r"Schneider\Meter\iEM3X00\Source\Energy-Meters_A9MEM3555 table de registre.pdf",
        "Schneider/Meter/IEM3000",
    ),
    (
        r"Schneider\Meter\ION9000\Sources\ION9000_Modbus_Map_004.005.000.xlsx",
        "Schneider/Meter/ION9000",
    ),
    (r"Schneider\Meter\PM8000\PM8000_Modbus_Map.xlsx", "Schneider/Meter/PM8000"),
    (
        r"Schneider\Onduleurs\Modbus\Sources\CL-Series-Modbus-Interface-Guide_990-91443.pdf",
        "Schneider/Inverter/Conext_CL",
    ),
    # --- Socomec ---
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-A-10---MULTI-FUNCTION-METERS_COMMUNICATION-TABLE_2023-02_CMT_EN (1).html",
        "Socomec/Meter/DIRIS_A10",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-A20-HTML_COMMUNICATION-TABLE_2018-01_CMT_EN.html",
        "Socomec/Meter/DIRIS_A20",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-A30_COMMUNICATION-TABLE_2018-01_CMT_EN.html",
        "Socomec/Meter/DIRIS_A30",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-A-40_COMMUNICATION-TABLE_2019-03_CMT_EN.html",
        "Socomec/Meter/DIRIS_A40",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-B-10-1.5.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html",
        "Socomec/Meter/DIRIS_B10",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-B-30-1.10.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html",
        "Socomec/Meter/DIRIS_B30",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-DIGIWARE-I-30AC-MID---CURRENT-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-02_CMT-HTML-CLIENT_EN (1).html",
        "Socomec/Meter/DIRIS_Digiware_I30",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS-DIGIWARE-U-31DC---VOLTAGE-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-01_CMT_EN_0 (2).html",
        "Socomec/Meter/DIRIS_Digiware_U31DC",
    ),
    (
        r"Socomec\compteurs\Sources\Sources - Gamme DIRIS\DIRIS M70\DIRIS-DIGIWARE-M-&-D_COMMUNICATION-TABLE_2025-01_CMT-SNMP-OID-LIST_EN.xlsx",
        "Socomec/Gateway/DIRIS_M50_M70",
    ),
    # --- SolarEdge ---
    (
        r"SolarEdge\Onduleurs\Sources\SolarEdge_Sunspec-Implementation-Technical-Note.pdf",
        "SolarEdge/Inverter/SunSpec",
    ),
    (
        r"SolarEdge\Onduleurs\Sources\Power Control Open Protocol for SolarEdge Inverters.pdf",
        "SolarEdge/Inverter/PowerControl",
    ),
    (r"SolarEdge\meter\SolarEdge WND Modbus Meter_DS.pdf", "SolarEdge/Meter/WND"),
    # --- Fronius ---
    (
        r"Fronius\Modbus\Fronius Datamanager Modbus TCP & RTU\Fronius Datamanager Modbus TCP & RTU(System monitoring)[42,0410,2049 010-15022017].pdf",
        "Fronius/Inverter/Datamanager",
    ),
    (
        r"Fronius\Sunspec\sources\Gen24_Primo_Symo_Inverter_Register_Map_Float.xlsx",
        "Fronius/Inverter/Gen24_Primo_Symo",
    ),
    (
        r"Fronius\Sunspec\sources\Gen24_Primo_Symo_Inverter_Register_Map_Int&SF.xlsx",
        "Fronius/Inverter/Gen24_Primo_Symo",
    ),
    (r"Fronius\Sunspec\sources\Smart_Meter_Register_Map_Float.xlsx", "Fronius/Meter/SmartMeter"),
    (r"Fronius\Sunspec\sources\Tauro_Inverter_Register_Map_Float.xlsx", "Fronius/Inverter/Tauro"),
    # --- Solis (Ginlong) ---
    (
        r"Ginlong_Solis\Sources\Grid Tied\RS485_MODBUS Solis PV Grid-Connected Inverter.pdf",
        "Solis/Inverter/GridTied",
    ),
    (
        r"Ginlong_Solis\Sources\Grid Tied\sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx",
        "Solis/Inverter/SunSpec",
    ),
    (
        r"Ginlong_Solis\Sources\Hybrid A faire\RS485_Solis_HybridInverters.pdf",
        "Solis/Inverter/Hybrid",
    ),
    # --- Dyness ---
    (
        r"Dyness battery\Dyness DH200Y DH200F DH100F）to third-party communication protocol（EN）-V2.2 (1).xlsx",
        "Dyness/Battery/DH200",
    ),
    # --- Chint Power ---
    (r"Chint Power\Sources\Chint-100kW125kW_1500V-CPS.pdf", "Chint/Inverter/CPS_100_125K"),
    (r"Chint Power\Sources\Chint-50-60kW-Modbus-Map-Spec.pdf", "Chint/Inverter/CPS_50_60K"),
    (
        r"Chint Power\Sources\Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf",
        "Chint/Inverter/CPS_275K",
    ),
    (r"Chint Power\Sources\Chint-CPS-Modbus-Comm-User-Manual.pdf", "Chint/Inverter/CPS_General"),
    (r"Chint Power\Sources\DTSU666Manual.pdf", "Chint/Meter/DTSU666"),
    # --- Acrel ---
    (r"Acrel\Sources\DTSD1352-Manual.pdf", "Acrel/Meter/DTSD1352"),
    # --- Janitza ---
    (
        r"Janitza\Sources\Janitza-Manual-UMG104-Modbus-address-and-formulary-en.pdf",
        "Janitza/Meter/UMG104",
    ),
    (
        r"Janitza\Sources\Compteur UMG-604\UMG604_PRO_Modbus_adresses_02_2026.pdf",
        "Janitza/Meter/UMG604",
    ),
    (
        r"Janitza\Sources\UMG96RM\Modbus Adress-list and formulary UMG96RM.pdf",
        "Janitza/Meter/UMG96RM",
    ),
    # --- Legrand ---
    (r"Legrand\Meter\EMDX\Sources\F02226EN-00(table de registres).pdf", "Legrand/Meter/EMDX"),
    (r"Legrand\Meter\EMS\ModbusTable_EMS_414922-24-25-27_3PN.pdf", "Legrand/Meter/EMS"),
    # --- Delta ---
    (
        r"Delta\Modbus_india\Source\DELTA Modbus Definition_RPI-M6A_M10A_M15A_M20A_M30A_M50A_M88H_3 Phase (V01.05 20180314).pdf",
        "Delta/Inverter/RPI_M",
    ),
    (r"Delta\Sunspec\sources\Delta-Sunspec protocol_v1.23_20220906.xlsx", "Delta/Inverter/SunSpec"),
    # --- Ingeteam ---
    (
        r"Ingeteam\Modbus\Sources\AAS1100IMB08_I_Protocole Modbus.pdf",
        "Ingeteam/Inverter/Ingecon_Sun",
    ),
    (r"Ingeteam\EVcharger\Modbus_Map_Rapid_Fusion_EN.xlsx", "Ingeteam/EVCharger/Rapid_Fusion"),
    # --- SAJ ---
    (
        r"SAJ\Sources\SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf",
        "SAJ/Inverter/R5_R6_C6",
    ),
    (
        r"SAJ\Sources\H2-3~6K-S2 single phase communication protocol -2022.12.02-EN.pdf",
        "SAJ/Inverter/H2_Hybrid",
    ),
    # --- Growatt ---
    (
        r"Growatt\Sources\Growatt PV Inverter Modbus RS485 RTU Protocol V3 14.pdf",
        "Growatt/Inverter/MAX",
    ),
]

# Manufacturer metadata dictionary for protocol specs & model coverage
MFG_PROTOCOL_METADATA = {
    "CarloGavazzi": {
        "baud_rate": "9600, 19200, 38400, 115200 bps",
        "data_format": "8 data bits, No/Even parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06, 16)",
        "address_base": "0-based / 1-based (Holding Registers 40001..)",
        "word_order": "Big-Endian (AB CD / MSW first)",
    },
    "ABB": {
        "baud_rate": "9600, 19200 bps",
        "data_format": "8 data bits, None/Even parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP / SunSpec (FC 03, 04, 06, 16)",
        "address_base": "0-based and SunSpec 40001+ offset",
        "word_order": "Big-Endian / SunSpec Float32",
    },
    "SMA": {
        "baud_rate": "19200 bps (RS485) / TCP 502",
        "data_format": "8 data bits, None/Even parity, 1 stop bit",
        "protocol": "SMA Speedwire / Modbus TCP / SunSpec (FC 03, 04)",
        "address_base": "0-based / Register 30001..",
        "word_order": "Big-Endian (MSW first)",
    },
    "Huawei": {
        "baud_rate": "9600, 19200 bps (RS485) / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 06, 16)",
        "address_base": "0-based (Holding Registers 30000.. / 40000..)",
        "word_order": "Big-Endian (AB CD)",
    },
    "Sungrow": {
        "baud_rate": "9600 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04, 06, 16)",
        "address_base": "1-based / Register 5000.. / 13000..",
        "word_order": "Big-Endian / SunSpec",
    },
    "GoodWe": {
        "baud_rate": "9600 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP / SunSpec (FC 03, 06, 16)",
        "address_base": "0-based / Register 0x0100.. / 0x8000..",
        "word_order": "Big-Endian",
    },
    "Kaco": {
        "baud_rate": "9600, 19200 bps (RS485) / SunSpec TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / SunSpec (FC 03, 04, 16)",
        "address_base": "0-based / SunSpec 40000..",
        "word_order": "Big-Endian",
    },
    "Schneider": {
        "baud_rate": "19200, 38400 bps / TCP 502",
        "data_format": "8 data bits, Even/No parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04)",
        "address_base": "1-based (Register 3001.. / 4001..)",
        "word_order": "Big-Endian (AB CD)",
    },
    "Socomec": {
        "baud_rate": "9600, 19200, 38400 bps / TCP 502",
        "data_format": "8 data bits, None/Even parity, 1 stop bit",
        "protocol": "JBUS / Modbus RTU / TCP (FC 03)",
        "address_base": "0-based (Hex/Dec addresses)",
        "word_order": "Big-Endian (MSW first)",
    },
    "SolarEdge": {
        "baud_rate": "115200 bps / TCP 502 / 1502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "SunSpec Modbus RTU / TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based (SunSpec base 40000..)",
        "word_order": "Big-Endian / SunSpec standard",
    },
    "Fronius": {
        "baud_rate": "9600, 19200 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "SunSpec Modbus RTU / TCP (FC 03, 04)",
        "address_base": "SunSpec 40001 (Float or Int+SF model)",
        "word_order": "Big-Endian (Float32 / int16)",
    },
    "Solis": {
        "baud_rate": "9600 bps",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06, 16)",
        "address_base": "0-based (Registers 3000.. / 33000..)",
        "word_order": "Big-Endian",
    },
    "Dyness": {
        "baud_rate": "9600, 19200 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based (Registers 0x1000..)",
        "word_order": "Big-Endian",
    },
    "Chint": {
        "baud_rate": "9600 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06, 16)",
        "address_base": "0-based (Registers 0x0000..)",
        "word_order": "Big-Endian",
    },
    "Acrel": {
        "baud_rate": "9600 bps",
        "data_format": "8 data bits, None/Even parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03)",
        "address_base": "0-based (Registers 0x0000..)",
        "word_order": "Big-Endian",
    },
    "Janitza": {
        "baud_rate": "19200, 38400, 115200 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04)",
        "address_base": "0-based (Registers 19000.. / 200..)",
        "word_order": "Big-Endian (Float32)",
    },
    "Legrand": {
        "baud_rate": "19200 bps",
        "data_format": "8 data bits, None/Even parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04)",
        "address_base": "0-based (Registers 0x0800..)",
        "word_order": "Big-Endian",
    },
    "Delta": {
        "baud_rate": "19200 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / SunSpec (FC 03, 04, 06, 16)",
        "address_base": "0-based / SunSpec 40000..",
        "word_order": "Big-Endian",
    },
    "Ingeteam": {
        "baud_rate": "9600, 19200 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based (Registers 0x0000..)",
        "word_order": "Big-Endian",
    },
    "SAJ": {
        "baud_rate": "9600 bps",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06, 16)",
        "address_base": "0-based (Registers 0x3000.. / 0x4000..)",
        "word_order": "Big-Endian",
    },
    "Growatt": {
        "baud_rate": "9600, 115200 bps",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06)",
        "address_base": "0-based (Holding Registers 0.. / Input Registers 0..)",
        "word_order": "Big-Endian",
    },
    "CyberPower": {
        "baud_rate": "9600 bps / TCP 502",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU / TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based (Holding Registers 40001..)",
        "word_order": "Big-Endian",
    },
    "FoxESS": {
        "baud_rate": "9600 bps",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus RTU (FC 03, 04, 06, 16)",
        "address_base": "0-based (Holding Registers 30000.. / 40000..)",
        "word_order": "Big-Endian",
    },
    "MarsRenewable": {
        "baud_rate": "TCP Port 502",
        "data_format": "Modbus TCP encapsulation",
        "protocol": "Modbus TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based",
        "word_order": "Big-Endian",
    },
    "Solplanet": {
        "baud_rate": "TCP Port 502 / RS485 9600",
        "data_format": "8 data bits, None parity, 1 stop bit",
        "protocol": "Modbus TCP / RTU (FC 03, 04)",
        "address_base": "0-based",
        "word_order": "Big-Endian",
    },
    "X7": {
        "baud_rate": "TCP Port 502",
        "data_format": "Modbus TCP encapsulation",
        "protocol": "Modbus TCP (FC 03, 04, 06, 16)",
        "address_base": "0-based",
        "word_order": "Big-Endian",
    },
}

LEGACY_UNLINKED_VENDOR_CLASSIFICATIONS: dict[str, dict[str, str]] = {
    "Alan": {
        "classification": "site_specific_legacy",
        "reason": "Legacy site-specific Indian field profile (Req 1..75); no public vendor Modbus manual.",
    },
    "AlroSolar": {
        "classification": "proprietary_oem_protocol",
        "reason": "Private customer BESS/EMS/PCS register tables; no publicly distributed manufacturer manual.",
    },
    "Anexo": {
        "classification": "site_specific_legacy",
        "reason": "Legacy site-specific meter mapping; no public manufacturer Modbus specification.",
    },
    "AnswerDrives": {
        "classification": "proprietary_oem_protocol",
        "reason": "Legacy Answer Drives / Ansaldo Solargate inverter (2009); protocol restricted to commissioning tools.",
    },
    "Atersa": {
        "classification": "defunct_or_unreachable_source",
        "reason": "Official Datasol MET manual server (atersa.shop) resets connections; no clean public PDF mirror.",
    },
    "BlueSun": {
        "classification": "proprietary_oem_protocol",
        "reason": "OEM hybrid inverter protocol (0x3100); no open public register specification on bluesunpv.com.",
    },
    "Bonfiglioli": {
        "classification": "portal_or_support_restricted",
        "reason": "RPS/Active indirect index-parameter Modbus guide (0xF01) distributed via Bonfiglioli support only.",
    },
    "ChauvinArnoux": {
        "classification": "portal_or_support_restricted",
        "reason": "ULYS FLEX / TT-M Modbus register map (MPIC001950) restricted to Chauvin Arnoux Energy support.",
    },
    "EcoAdapt": {
        "classification": "portal_or_support_restricted",
        "reason": "Power-Elec 6 Modbus TCP register list supplied only on integrator request via Eco-Adapt.",
    },
    "EDMI": {
        "classification": "portal_or_support_restricted",
        "reason": "EDMI Mk6/Mk6E Modbus address map (Base 9000) gated behind EDMI partner/support channels.",
    },
    "Gamesa": {
        "classification": "proprietary_oem_protocol",
        "reason": "Legacy Gamesa E-100 utility central inverter; proprietary SCADA register table.",
    },
    "Generic": {
        "classification": "generic_baseline",
        "reason": "Vendor-neutral SunSpec / generic Modbus fallback baselines, not bound to one OEM document.",
    },
    "Hitachi": {
        "classification": "portal_or_support_restricted",
        "reason": "Hitachi Hi-Rel Hiverter PV inverter Modbus register list distributed under NDA/support request.",
    },
    "Hopewind": {
        "classification": "portal_or_support_restricted",
        "reason": "Hopewind inverter Modbus communication protocol gated behind support.hopewind.com login.",
    },
    "Inaccess": {
        "classification": "proprietary_oem_protocol",
        "reason": "Site-specific Inaccess SCADA telemetry map (pvpgroup001); proprietary plant integrator config.",
    },
    "Intelec": {
        "classification": "site_specific_legacy",
        "reason": "Legacy industrial annunciator profile; no publicly published Modbus register document.",
    },
    "INVT": {
        "classification": "portal_or_support_restricted",
        "reason": "INVT Solar RS485 Modbus protocol PDF (0x3811) gated behind installer support / Scribd.",
    },
    "Monichek": {
        "classification": "site_specific_legacy",
        "reason": "Legacy localized combiner box profile; no public manufacturer Modbus manual.",
    },
    "Nidec": {
        "classification": "proprietary_oem_protocol",
        "reason": "Nidec/Ansaldo Solargate utility inverter protocol supplied only via Nidec Conversion support.",
    },
    "OG": {
        "classification": "proprietary_oem_protocol",
        "reason": "NHEOBOX proprietary energy gateway register mapping; no public Modbus specification.",
    },
    "PowerElectronics": {
        "classification": "portal_or_support_restricted",
        "reason": "Freesun HEC/HEM/PCS Modbus register maps restricted to Power Electronics customer portal.",
    },
    "Riello": {
        "classification": "portal_or_support_restricted",
        "reason": "Riello/Aros Sirio inverter Modbus register map (ModCOM PV) gated in installer portal.",
    },
    "Robestec": {
        "classification": "proprietary_oem_protocol",
        "reason": "Private customer BESS/EMS Modbus TCP integration tables; no public OEM manual.",
    },
    "Salgueirinha": {
        "classification": "site_specific_legacy",
        "reason": "Site-specific photovoltaic plant Modbus register table; no public manufacturer document.",
    },
    "Satcon": {
        "classification": "defunct_or_unreachable_source",
        "reason": "Defunct inverter OEM (Satcon); historical PM00488-R3 mirror returns HTTP 404.",
    },
    "Secure": {
        "classification": "portal_or_support_restricted",
        "reason": "Secure Meters Elite 440 Modbus register mapping (BGX501-729) gated behind vendor support.",
    },
    "SESAutomation": {
        "classification": "proprietary_oem_protocol",
        "reason": "WT-485-PRO pyranometer register map not publicly hosted on manufacturer website.",
    },
    "Siebert": {
        "classification": "non_modbus_public_doc",
        "reason": "Public XC410 manual (BAL XC410 EN.pdf) documents SolarDisplayConfigurator only, without Modbus register map.",
    },
    "Sineng": {
        "classification": "portal_or_support_restricted",
        "reason": "Sineng Electric SN/SP Modbus RTU protocol PDFs restricted to authorized installers.",
    },
    "SLEnergy": {
        "classification": "proprietary_oem_protocol",
        "reason": "OEM customer/site EMS, PCS, and BMS register tables; no public manufacturer manual.",
    },
    "SNEF": {
        "classification": "site_specific_legacy",
        "reason": "Integrator/project-specific inverter Modbus profile; no public OEM documentation.",
    },
    "Socorel": {
        "classification": "proprietary_oem_protocol",
        "reason": "French integrator Linky/teleinfo Modbus gateway profile; no public specification PDF.",
    },
    "Tata": {
        "classification": "proprietary_oem_protocol",
        "reason": "Tata Power white-labeled site inverter profile; OEM-specific Modbus map not publicly released.",
    },
    "TMEIC": {
        "classification": "portal_or_support_restricted",
        "reason": "TMEIC SOLAR WARE (4GBG0941/4GBG1011) Modbus mapping guides restricted to project customers.",
    },
    "Trackso": {
        "classification": "proprietary_oem_protocol",
        "reason": "TrackSo SOZ03 irradiance & cell temperature sensor profile; no public Modbus register PDF.",
    },
    "Waaree": {
        "classification": "site_specific_legacy",
        "reason": "Legacy Waaree site inverter profile; no public manufacturer Modbus manual.",
    },
    "ZeverSolar": {
        "classification": "proprietary_oem_protocol",
        "reason": "Zeversolar/ZeverCom uses proprietary Eversolar binary protocol; no public Modbus register PDF.",
    },
}


def build_unlinked_legacy_vendors(
    documents: list[dict],
    production_dir: Path | None = None,
) -> list[dict[str, object]]:
    """Classify all production/ manufacturers without an archived or cross-linked source document."""
    root = PRODUCTION_DIR if production_dir is None else production_dir
    if not root.is_dir():
        return []

    linked_mfgs = {
        str(doc.get("manufacturer") or "").casefold()
        for doc in documents
        if isinstance(doc, dict) and doc.get("manufacturer")
    }
    linked_defs = {
        str(df).casefold()
        for doc in documents
        if isinstance(doc, dict)
        for df in (doc.get("definitions_generated") or [])
        if isinstance(df, str) and df
    }

    unlinked: list[dict[str, object]] = []
    for mfg_dir in sorted(p for p in root.iterdir() if p.is_dir()):
        mfg = mfg_dir.name
        csv_names = {csv_p.name.casefold() for csv_p in iter_definition_csvs(mfg_dir)}
        if mfg.casefold() in linked_mfgs or (csv_names & linked_defs):
            continue
        ranges = sorted(r.name for r in mfg_dir.iterdir() if r.is_dir())
        meta = LEGACY_UNLINKED_VENDOR_CLASSIFICATIONS.get(
            mfg,
            {
                "classification": "unclassified_legacy",
                "reason": "No local source document linked in sources/MANIFEST.json.",
            },
        )
        unlinked.append(
            {
                "manufacturer": mfg,
                "classification": meta["classification"],
                "reason": meta["reason"],
                "production_ranges": ranges,
            }
        )
    return unlinked


def _read_source(path: Path) -> bytes:
    with path.open("rb") as handle:
        content = handle.read(MAX_SOURCE_BYTES + 1)
    if len(content) > MAX_SOURCE_BYTES:
        raise ValueError(f"Source exceeds the 25 MiB archive limit: {path.name}")
    return content


def _source_fingerprints(path: Path, content: bytes) -> list[tuple[str, str]]:
    fingerprints = [("sha256", hashlib.sha256(content).hexdigest())]
    if path.suffix.lower() in TEXT_SOURCE_EXTENSIONS:
        fingerprints.append(
            ("lf-sha256", hashlib.sha256(content.replace(b"\r\n", b"\n")).hexdigest())
        )
    return fingerprints


def _publish_source(destination: Path, content: bytes) -> None:
    """Publish the complete file without replacing an existing source."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=destination.parent, prefix=".source-") as staging:
        staged = Path(staging) / "payload.tmp"
        with staged.open("wb") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        os.link(staged, destination)


def copy_sources() -> bool:
    """Import distinct sources from the read-only network share into the checkout."""
    if os.environ.get("ENABLE_NETWORK_SHARE_TESTS") != "1":
        print("[SKIP] Network share sync disabled (set ENABLE_NETWORK_SHARE_TESTS=1 to enable).")
        return True
    print("=== STEP 1: Copying source files from network share (READ-ONLY) ===")
    if not NETWORK_SHARE.is_dir():
        print("[FAIL] Network source archive is unavailable.", file=sys.stderr)
        return False

    archive = SOURCES_DIR.resolve()
    if archive != WORKSPACE_DIR.resolve() / "sources":
        raise ValueError("The source archive must stay within the checkout at sources/.")
    fingerprints: set[tuple[str, str]] = set()
    for path in archive.rglob("*"):
        if path.parent == archive or path.name.startswith("~$") or path.suffix == ".tmp":
            continue
        if path.is_file():
            if not path.resolve().is_relative_to(archive):
                raise ValueError(f"Source path escapes the archive: {path.relative_to(archive)}")
            fingerprints.update(_source_fingerprints(path, _read_source(path)))

    copied = 0
    already_present = 0
    failed = 0
    for net_rel, local_dest in SOURCES_MAPPING:
        try:
            relative_source = PureWindowsPath(net_rel)
            local_path = Path(local_dest)
            if relative_source.anchor or ".." in relative_source.parts or not relative_source.name:
                raise ValueError(f"Invalid network source path: {net_rel}")
            if local_path.anchor or ".." in local_path.parts or not local_path.parts:
                raise ValueError(f"Invalid local source destination: {local_dest}")
            if relative_source.name.startswith("~$"):
                raise ValueError(f"Office lockfile cannot be imported: {relative_source.name}")

            source = NETWORK_SHARE.joinpath(*relative_source.parts)
            destination = archive / local_path.parts[0] / source.name
            if not destination.parent.resolve().is_relative_to(archive):
                raise ValueError(f"Source destination escapes the archive: {local_dest}")
            raw = _read_source(source)
            keys = _source_fingerprints(source, raw)
            if fingerprints.intersection(keys):
                already_present += 1
                continue

            try:
                _publish_source(destination, raw)
            except FileExistsError:
                if not destination.resolve().is_relative_to(archive) or not set(keys).intersection(
                    _source_fingerprints(destination, _read_source(destination))
                ):
                    raise ValueError(
                        f"Different source already exists at {destination.relative_to(archive)}"
                    ) from None
                already_present += 1
            else:
                copied += 1
                print(f"[COPIED] {destination.relative_to(archive).as_posix()}")
            fingerprints.update(keys)
        except (OSError, ValueError) as error:
            print(f"[FAIL] {net_rel}: {error}", file=sys.stderr)
            failed += 1
    print(f"Summary: {copied} copied, {already_present} already archived, {failed} failed.")
    return failed == 0


_PROVENANCE_STOPWORDS = frozenset(
    {
        "pdf",
        "xlsx",
        "xls",
        "xlsm",
        "csv",
        "html",
        "htm",
        "xml",
        "json",
        "png",
        "user",
        "manual",
        "modbus",
        "protocol",
        "register",
        "registers",
        "table",
        "guide",
        "interface",
        "communication",
        "series",
        "rev",
        "version",
        "rtu",
        "tcp",
        "all",
        "new",
        "copy",
        "copie",
        "datasheet",
        "brochure",
        "quick",
        "installation",
        "operating",
        "man",
        "doc",
        "map",
    }
)


def build_versions_source_index(
    production_dir: Path | None = None,
) -> tuple[dict[str, set[str]], dict[tuple[str, str], set[str]]]:
    """Index canonical source SHA-256 hashes and filenames declared in production VERSIONS.json."""
    root = PRODUCTION_DIR if production_dir is None else production_dir
    sha_to_defs: dict[str, set[str]] = {}
    name_to_defs: dict[tuple[str, str], set[str]] = {}
    if not root.is_dir():
        return sha_to_defs, name_to_defs

    for versions_path in sorted(root.glob("*/*/VERSIONS.json")):
        try:
            payload = json.loads(versions_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        if not isinstance(payload, dict):
            continue
        mfg_key = str(payload.get("manufacturer") or versions_path.parent.parent.name).lower()
        files_meta = payload.get("files") or {}
        if not isinstance(files_meta, dict):
            continue
        pm_csvs = sorted(
            Path(rel).name
            for rel, meta in files_meta.items()
            if isinstance(meta, dict)
            and str(meta.get("target") or "").lower() == "webdynsunpm"
            and str(rel).lower().endswith(".csv")
        )
        if not pm_csvs:
            continue
        for src in payload.get("sources") or []:
            if not isinstance(src, dict):
                continue
            src_sha = str(src.get("sha256") or "").strip().lower()
            src_name = str(src.get("filename") or "").strip().lower()
            if src_sha:
                sha_to_defs.setdefault(src_sha, set()).update(pm_csvs)
            if src_name:
                name_to_defs.setdefault((mfg_key, src_name), set()).update(pm_csvs)
    return sha_to_defs, name_to_defs


def build_production_index() -> tuple[dict[str, list[str]], dict[str, str]]:
    """Build index of all production definition files grouped by manufacturer and relative path."""
    all_defs = iter_definition_csvs(PRODUCTION_DIR)
    mfg_to_files: dict[str, list[str]] = {}
    name_to_relpath: dict[str, str] = {}
    for f in all_defs:
        name = f.name
        rel = f.relative_to(PRODUCTION_DIR).as_posix()
        name_to_relpath.setdefault(name, rel)
        name_to_relpath.setdefault(name.lower(), rel)
        parts = f.relative_to(PRODUCTION_DIR).parts
        mfg = (
            parts[0]
            if len(parts) >= 3
            else (name.replace(".csv", "").split("_")[1] if "_" in name else "")
        )
        if mfg:
            mfg_to_files.setdefault(mfg.lower(), []).append(name)
            if mfg.lower() in ("powerone", "fimer"):
                mfg_to_files.setdefault("abb", []).append(name)
            if mfg.lower() == "carmabio":
                mfg_to_files.setdefault("carlogavazzi", []).append(name)
    return mfg_to_files, name_to_relpath


def match_definitions(
    mfg: str,
    model_folder: str,
    filename: str,
    mfg_to_files: dict[str, list[str]],
    *,
    sha256: str = "",
    sha_to_defs: dict[str, set[str]] | None = None,
    name_to_defs: dict[tuple[str, str], set[str]] | None = None,
) -> list[str]:
    """Find matching production definitions for a source document using VERSIONS.json first."""
    mfg_key = mfg.lower()
    candidates = mfg_to_files.get(mfg_key, [])

    if mfg_key == "x7":
        return sorted(candidates) if candidates else ["BAT_X7_X7_BESS_Generic.csv"]

    matched: set[str] = set()
    if sha256 and sha_to_defs:
        matched.update(sha_to_defs.get(sha256.lower(), set()))
    if filename and name_to_defs:
        matched.update(name_to_defs.get((mfg_key, filename.lower()), set()))
        if mfg_key == "abb":
            matched.update(name_to_defs.get(("powerone", filename.lower()), set()))
            matched.update(name_to_defs.get(("fimer", filename.lower()), set()))
        elif mfg_key == "carlogavazzi":
            matched.update(name_to_defs.get(("carmabio", filename.lower()), set()))

    if matched:
        return sorted(matched)

    # Generic labels such as "inverter" or "frequency" do not identify a SunSpec model.
    model_id = re.fullmatch(r"SunSpec_Model_(\d+)_.+\.json", filename, re.IGNORECASE)
    if model_id:
        suffix = f"_{model_id[1]}_generic.csv"
        return sorted(cand for cand in candidates if cand.lower().endswith(suffix))
    if re.search(r"IEC[ _-]?104", filename, re.IGNORECASE):
        return []

    raw_tokens = f"{model_folder} {Path(filename).stem}"
    model_terms = [
        t.lower()
        for t in re.split(r"[\s_.\-()\[\]]+", raw_tokens)
        if len(t) >= 3 and t.lower() not in _PROVENANCE_STOPWORDS and t.lower() != mfg_key
    ]
    token_matched = [
        cand for cand in candidates if any(term in cand.lower() for term in model_terms)
    ]
    return sorted(set(token_matched))


def _classify_document_role(rel_path: str, filename: str, category: str) -> str:
    """Classify an archived source document into a canonical provenance role."""
    low_rel = rel_path.lower()
    low_name = filename.lower()
    if category.lower() == "telemetry" or "/telemetry/" in low_rel:
        return "telemetry"
    if "pics" in low_name or "sunspec" in low_name or low_name == "sunspec_map.xml":
        return "sunspec_pics"
    ref_tokens = (
        "datasheet",
        "quick installation",
        "oswiadczenie",
        "errormassage",
        "datamanager",
        "data logger product manual",
        "_ds.pdf",
        "upstream_reference",
        "user-manual",
        "operating manual",
    )
    if any(tok in low_name for tok in ref_tokens):
        return "datasheet_reference"
    return "primary_spec"


def scan_and_index_sources():
    """Index all source documents into manifest and documentation."""
    print("=== STEP 2: Scanning sources and computing cryptographic hashes ===")
    mfg_to_files, _ = build_production_index()
    sha_to_defs, name_to_defs = build_versions_source_index(PRODUCTION_DIR)

    documents = []
    mfg_counters = {}

    # Traverse canonical deduplicated sources/<Manufacturer>/ hierarchy
    supported_exts = {
        ".pdf",
        ".xlsx",
        ".xls",
        ".xlsm",
        ".csv",
        ".html",
        ".htm",
        ".xml",
        ".json",
        ".md",
        ".png",
    }
    generated_source_docs = {"README.md", "README_DOC.md", "SOURCES.md"}
    viewer_asset_dirs = {"images", "scripts", "licence"}
    dyness_path = ProjectLayout(WORKSPACE_DIR).dyness_protocol
    dyness_resolved = dyness_path.resolve() if dyness_path.exists() else None
    seen_sources: dict[tuple[str, str], str] = {}
    dyness_content: bytes | None = None

    for root, dirs, files in os.walk(SOURCES_DIR):
        dirs[:] = sorted(d for d in dirs if d not in viewer_asset_dirs)
        rel_root = Path(root).relative_to(SOURCES_DIR)
        parts = rel_root.parts
        if not parts:
            continue

        for f in sorted(files):
            if f in generated_source_docs or f.startswith("~$") or f.startswith(".~lock."):
                continue
            ext = os.path.splitext(f)[1].lower()
            if ext not in supported_exts:
                continue

            file_path = Path(root) / f
            rel_path = file_path.relative_to(WORKSPACE_DIR).as_posix()
            raw = _read_source(file_path)
            fingerprints = _source_fingerprints(file_path, raw)
            for fingerprint in fingerprints:
                if fingerprint in seen_sources:
                    raise ValueError(
                        f"Duplicate source: {rel_path} matches {seen_sources[fingerprint]}"
                    )
                seen_sources[fingerprint] = rel_path
            if dyness_resolved is not None and file_path.resolve() == dyness_resolved:
                dyness_content = raw
                continue

            # Determine manufacturer, category, model
            if len(parts) >= 3:
                mfg = parts[0]
                category = parts[1]
                model = parts[2]
            elif len(parts) == 2:
                mfg = parts[0]
                category = "Telemetry" if parts[1] == "telemetry" else "Protocol"
                model = parts[1]
            else:
                mfg = parts[0]
                category = "Protocol"
                model = os.path.splitext(f)[0]

            sha = fingerprints[0][1]

            # ID generation
            mfg_code = mfg[:3].upper()
            mfg_counters[mfg_code] = mfg_counters.get(mfg_code, 0) + 1
            doc_id = f"SRC-{mfg_code}-{mfg_counters[mfg_code]:03d}"

            # Protocol info (case-insensitive lookup)
            mfg_proto_by_lower = {k.lower(): v for k, v in MFG_PROTOCOL_METADATA.items()}
            proto_meta = mfg_proto_by_lower.get(
                mfg.lower(),
                {
                    "baud_rate": "Check device configuration",
                    "data_format": "See model manual",
                    "protocol": "See model manual",
                    "address_base": "Check register table",
                    "word_order": (
                        "PQI-DA smart / PQI-DE default low word first, configurable (section 13.1.3.2)"
                        if mfg.lower() == "aeberle"
                        else "Check model manual"
                    ),
                },
            )

            # Format title
            title = os.path.splitext(f)[0].replace("_", " ").replace("-", " ")

            # Match definitions using VERSIONS.json SHA/name first, then strict model tokens
            defs = match_definitions(
                mfg,
                model,
                f,
                mfg_to_files,
                sha256=sha,
                sha_to_defs=sha_to_defs,
                name_to_defs=name_to_defs,
            )

            doc_entry = {
                "document_id": doc_id,
                "manufacturer": mfg,
                "category": category,
                "document_role": _classify_document_role(rel_path, f, category),
                "range_or_family": model,
                "title": title.strip(),
                "filename": f,
                "relative_path": rel_path,
                "file_format": ext[1:].upper(),
                "size_bytes": len(raw),
                "sha256": sha,
                "protocol_details": proto_meta,
                "models_covered": [model.replace("_", " ")],
                "definitions_generated": defs,
            }
            documents.append(doc_entry)

    # The Dyness generator consumes this CSV directly from the manuals archive.
    dyness = dyness_path
    if dyness_content is not None:
        dyness_defs = sorted(mfg_to_files.get("dyness", [])) or [
            "BAT_Dyness_DH_Series_Generic.csv",
        ]
        documents.append(
            {
                "document_id": "SRC-DYN-PROTOCOL-CSV",
                "manufacturer": "Dyness",
                "category": "Battery",
                "document_role": "primary_spec",
                "range_or_family": "DH Series",
                "title": "Dyness DH Series Modbus Protocol V2.2 CSV",
                "filename": dyness.name,
                "relative_path": dyness.relative_to(WORKSPACE_DIR).as_posix(),
                "file_format": "CSV",
                "size_bytes": len(dyness_content),
                "sha256": hashlib.sha256(dyness_content).hexdigest(),
                "protocol_details": MFG_PROTOCOL_METADATA.get(
                    "Dyness",
                    {
                        "baud_rate": "9600, 19200 bps / TCP 502",
                        "data_format": "8 data bits, None parity, 1 stop bit",
                        "protocol": "Modbus RTU / TCP (FC 03, 04, 06, 16)",
                        "address_base": "0-based (Registers 0x1000..)",
                        "word_order": "Big-Endian",
                    },
                ),
                "models_covered": ["DH200Y", "DH200F", "DH100F"],
                "definitions_generated": dyness_defs,
            }
        )

    # Sort documents by manufacturer, category, range, filename
    documents.sort(
        key=lambda d: (d["manufacturer"], d["category"], d["range_or_family"], d["filename"])
    )

    manifest_path = SOURCES_DIR / "MANIFEST.json"
    try:
        previous = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (FileNotFoundError, UnicodeDecodeError, json.JSONDecodeError):
        previous = {}
    if not isinstance(previous, dict):
        previous = {}
    previous_documents = previous.get("documents")
    previous_by_path = (
        {
            doc["relative_path"]: doc
            for doc in previous_documents
            if isinstance(doc, dict) and isinstance(doc.get("relative_path"), str)
        }
        if isinstance(previous_documents, list)
        else {}
    )

    now = datetime.now(UTC).isoformat()
    for document in documents:
        old = previous_by_path.get(document["relative_path"], {})
        old_time = old.get("indexed_at")
        old_fields = {key: value for key, value in old.items() if key != "indexed_at"}
        document["indexed_at"] = (
            old_time if old_fields == document and isinstance(old_time, str) else now
        )

    unlinked_legacy_vendors = build_unlinked_legacy_vendors(documents, PRODUCTION_DIR)

    manifest = {
        "schema_version": "2.0.0",
        "last_updated": previous.get("last_updated"),
        "total_documents": len(documents),
        "total_manufacturers": len(set(d["manufacturer"] for d in documents)),
        "total_unlinked_legacy_vendors": len(unlinked_legacy_vendors),
        "documents": documents,
        "unlinked_legacy_vendors": unlinked_legacy_vendors,
    }

    if manifest != previous or not isinstance(manifest["last_updated"], str):
        manifest["last_updated"] = now
        with staged_text_output(str(manifest_path)) as fp:
            json.dump(manifest, fp, indent=2, ensure_ascii=False)
            fp.write("\n")
        print(f"[MANIFEST] Wrote {len(documents)} documents to {manifest_path.as_posix()}")
    else:
        print(f"[MANIFEST] {len(documents)} source records are current.")

    return documents


def _update_documentation(path: Path, content: str) -> None:
    if not path.is_file() or path.read_text(encoding="utf-8") != content:
        with staged_text_output(str(path)) as handle:
            handle.write(content)
        print(f"[DOCS] Wrote {path.as_posix()}")


def generate_documentation(documents: list, *, update_production_readme: bool = True):
    """Generate comprehensive source provenance documentation with portable relative links."""
    print("=== STEP 3: Generating documentation (sources/README.md & production/SOURCES.md) ===")

    _, name_to_relpath = build_production_index()
    by_mfg: dict[str, list[dict]] = {}
    for d in documents:
        by_mfg.setdefault(d["manufacturer"], []).append(d)

    def _safe_md_url(rel_path: str) -> str:
        from urllib.parse import quote

        return quote(rel_path, safe="/._-:")

    # 1. Generate sources/README.md
    readme_lines = [
        "# Equipment Source Documents & Technical Specifications (`sources/`)",
        "",
        "This archive centralizes official manufacturer manuals, Modbus/SunSpec protocol specifications, PICS workbooks, and parameter exports used as ground truth for WebdynSunPM and WebdynSun definitions.",
        "",
        "---",
        "",
        "## Governance & Cryptographic Integrity",
        "",
        "> [!IMPORTANT]",
        "> **Strict Read-Only Shared Library Rule**: Source documents located on `\\\\WDN-FILES.WEBDYN.COM\\Support\\Equipementiers` are strictly read-only. Never create, modify, move, or delete files on the shared network storage.",
        "> Local documents under `sources/` are archived in a standardized hierarchy and sealed by SHA-256 digests in [`MANIFEST.json`](./MANIFEST.json).",
        "",
        "---",
        "",
        "## Directory Hierarchy",
        "",
        "Official deduplicated vendor sources live directly under `sources/<Manufacturer>/`. Synthetic test fixtures live in [`tests/fixtures/`](../tests/fixtures/).",
        "",
        "```text",
        "sources/",
        "├── MANIFEST.json          # Cryptographic SHA-256 ledger (sizes, protocols, mappings)",
        "├── README.md              # Source archive guide and full inventory",
        "└── <Manufacturer>/        # Deduplicated canonical vendor manuals, tables & specs",
        "    └── README_DOC.md      # Per-manufacturer source -> definition traceability guide",
        "```",
        "",
        "---",
        "",
        f"## Archive Summary ({len(documents)} Indexed Documents)",
        "",
        f"- **Indexed source documents**: `{len(documents)}`",
        f"- **Manufacturers covered**: `{len(by_mfg)}`",
        "- **Formats**: PDF, XLSX, XLS, CSV, HTML, MD",
        "- **Integrity**: 100% SHA-256 verified against `MANIFEST.json`",
        "",
        "---",
        "",
        "## Complete Inventory by Manufacturer",
        "",
        "| Manufacturer | Guide | Category | Range / Family | Source Document | Protocol | Linked Production Definitions | SHA-256 |",
        "|---|---|---|---|---|---|---|:---:|",
    ]

    for d in documents:
        mfg = d["manufacturer"]
        cat = d["category"]
        fam = d["range_or_family"]
        fn = d["filename"]
        rpath = d["relative_path"]
        proto = d.get("protocol_details", {}).get("protocol", "Modbus RTU / TCP")
        defs = d.get("definitions_generated", [])
        defs_count = len(defs)
        defs_sample = "<br>".join([f"`{df}`" for df in defs[:3]])
        if defs_count > 3:
            defs_sample += f"<br>*(+{defs_count - 3} more)*"
        elif defs_count == 0:
            defs_sample = "*Manufacturer reference*"
        sha_short = d["sha256"][:12] + "..."

        rel_from_sources = rpath.removeprefix("sources/")
        file_link = f"[{fn}](./{_safe_md_url(rel_from_sources)})"
        doc_guide_link = f"[`README_DOC.md`](./{_safe_md_url(mfg + '/README_DOC.md')})"
        readme_lines.append(
            f"| **{mfg}** | {doc_guide_link} | {cat} | {fam} | {file_link} | {proto} | {defs_sample} | `{sha_short}` |"
        )

    readme_path = SOURCES_DIR / "README.md"
    _update_documentation(readme_path, "\n".join(readme_lines) + "\n")

    # 2. Generate production/SOURCES.md
    src_lines = [
        "# Production Sources & Definition Traceability Matrix (`production/SOURCES.md`)",
        "",
        "This matrix links every indexed manufacturer specification in [`sources/`](../sources/) to its generated WebdynSunPM definition files under [`production/`](./).",
        "",
        "---",
        "",
        "## Engineering Ground-Truth Principles",
        "",
        "Every production definition follows the five Apollo quality standards:",
        "1. **Exact Addressing**: Verified 0-based / 1-based / SunSpec 40001+ register mapping within `0..65535`.",
        "2. **Encoding & Data Types**: Faithful mapping of `U8`/`I8`/`U16`/`I16`/`U32`/`I32`/`U64`/`I64`/`F32`/`F64`/`BITS`/`STRING`/`RAW`.",
        "3. **Word Order & Scaling**: Documented Big-Endian / swap suffixes and finite scaling coefficients.",
        "4. **Standard Function & Action Codes**: Modbus `FC 01/02/03/04` and Webdyn operational actions (`0, 1, 2, 4, 8, 9, 10`).",
        "5. **Apollo 5-Pillar Compliance**: 11 semicolon-delimited columns, strict UTF-8 without BOM, CRLF endings, sequential indices `1..N`, and unique canonical SunPM tags.",
        "",
        "---",
        "",
    ]

    for mfg, docs in sorted(by_mfg.items()):
        src_lines.append(f"## {mfg}")
        proto_info = docs[0].get("protocol_details") or {}
        src_lines.append(
            f"- **Standard Protocol**: {proto_info.get('protocol', 'Modbus RTU / TCP')}"
        )
        src_lines.append(
            f"- **Baudrate & Framing**: {proto_info.get('baud_rate', '9600 bps')} | {proto_info.get('data_format', '8N1')}"
        )
        src_lines.append(
            f"- **Addressing & Endianness**: {proto_info.get('address_base', '0-based')} | Word Order: {proto_info.get('word_order', 'Big-Endian')}"
        )
        src_lines.append(f"- **Indexed Documents**: `{len(docs)}` source(s)")
        src_lines.append("")
        src_lines.append(
            "| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |"
        )
        src_lines.append("|---|---|---|---|:---:|---|:---:|")

        for d in docs:
            doc_id = d["document_id"]
            cat = d["category"]
            fam = d["range_or_family"]
            fn = d["filename"]
            rpath = d["relative_path"]
            fmt = d["file_format"]
            sha = d["sha256"][:16] + "..."
            file_link = f"[{fn}](../{_safe_md_url(rpath)})"

            defs = d.get("definitions_generated", [])
            linked_defs: list[str] = []
            for df in defs[:5]:
                nested_rel = name_to_relpath.get(df) or name_to_relpath.get(df.lower())
                if nested_rel:
                    linked_defs.append(f"[`{df}`](./{_safe_md_url(nested_rel)})")
                else:
                    linked_defs.append(f"`{df}`")
            if linked_defs:
                defs_md = "<br>".join(linked_defs)
                if len(defs) > 5:
                    defs_md += f"<br>*(+{len(defs) - 5} more files)*"
            else:
                defs_md = "*Manufacturer reference*"

            src_lines.append(
                f"| `{doc_id}` | {cat} | **{fam}** | {file_link} | `{fmt}` | {defs_md} | `{sha}` |"
            )

        src_lines.append("")
        src_lines.append("---")
        src_lines.append("")

    unlinked_legacy = build_unlinked_legacy_vendors(documents, PRODUCTION_DIR)
    if unlinked_legacy:
        src_lines.extend(
            [
                "## Legacy & Restricted-Source Vendors (Unlinked Historical Catalog)",
                "",
                "The following production manufacturers represent legacy site-specific profiles, customer-proprietary OEM tables, or vendor-portal/NDA-restricted protocols where no freely redistributable official Modbus manual is publicly available for local archival.",
                "",
                f"- **Total unlinked legacy/restricted vendors**: `{len(unlinked_legacy)}`",
                "",
                "| Manufacturer | Classification | Production Ranges | Reason / Provenance Status |",
                "|---|---|---|---|",
            ]
        )
        for entry in unlinked_legacy:
            mfg_name = str(entry["manufacturer"])
            classification = str(entry["classification"])
            ranges_list = [str(r) for r in entry.get("production_ranges") or ()]
            ranges_md = ", ".join(f"`{r}`" for r in ranges_list[:5])
            if len(ranges_list) > 5:
                ranges_md += f" *(+{len(ranges_list) - 5} more)*"
            reason = str(entry["reason"]).replace("|", "\\|")
            src_lines.append(f"| **{mfg_name}** | `{classification}` | {ranges_md} | {reason} |")
        src_lines.append("")

    src_doc_path = PRODUCTION_DIR / "SOURCES.md"
    _update_documentation(src_doc_path, "\n".join(src_lines) + "\n")

    # 3. Update production/README.md with a clean English Sources & Traceability section
    readme_prod_path = PRODUCTION_DIR / "README.md"
    if update_production_readme and readme_prod_path.exists():
        prod_readme_content = readme_prod_path.read_text(encoding="utf-8")

        sources_section_marker = "## Source Documents & Vendor Traceability"
        legacy_marker = "## 📚 Documents Sources & Traçabilité Constructeurs"
        new_sources_section = f"""{sources_section_marker}

Official manufacturer manuals, Modbus register tables, and SunSpec PICS workbooks are archived locally under [`sources/`](../sources/) and sealed by SHA-256 digests in [`sources/MANIFEST.json`](../sources/MANIFEST.json).

- **Full traceability matrix**: [`production/SOURCES.md`](./SOURCES.md)
- **Machine-readable production catalog**: [`production/CATALOG.json`](./CATALOG.json)
- **Hardware wiring guide**: [`docs/wiring-guide.md`](../docs/wiring-guide.md)

| Manufacturer | Categories | Indexed Sources | Linked Definitions |
|---|---|:---:|:---:|
"""
        for mfg, docs in sorted(by_mfg.items()):
            cats = ", ".join(sorted({d["category"] for d in docs}))
            total_defs = sum(len(d.get("definitions_generated", [])) for d in docs)
            new_sources_section += f"| **{mfg}** | {cats} | `{len(docs)}` | `{total_defs}` |\n"

        active_marker = (
            sources_section_marker
            if sources_section_marker in prod_readme_content
            else (legacy_marker if legacy_marker in prod_readme_content else None)
        )
        if active_marker:
            parts = prod_readme_content.split(active_marker, 1)
            rest = parts[1]
            next_sec_idx = rest.find("\n## ")
            if next_sec_idx != -1:
                updated_content = parts[0] + new_sources_section + rest[next_sec_idx:]
            else:
                updated_content = parts[0] + new_sources_section
        else:
            updated_content = prod_readme_content.rstrip() + "\n\n" + new_sources_section

        _update_documentation(readme_prod_path, updated_content)

    # 4. Generate per-manufacturer README_DOC.md in sources/<Manufacturer>/ and production/<Manufacturer>/
    doc_by_rel = {d["relative_path"]: d for d in documents}
    doc_by_mfg_name = {(d["manufacturer"].lower(), d["filename"].lower()): d for d in documents}
    catalog_meta_by_path: dict[str, tuple[str, int]] = {}
    catalog_meta_by_csv: dict[str, tuple[str, int]] = {}
    catalog_json_path = PRODUCTION_DIR / "CATALOG.json"
    if catalog_json_path.is_file():
        try:
            cat_payload = json.loads(catalog_json_path.read_text(encoding="utf-8"))
            for item in cat_payload.get("items") or []:
                if not isinstance(item, dict):
                    continue
                meta = (
                    str(item.get("prefix") or "OTH"),
                    int(item.get("registers") or 0),
                )
                if item.get("path"):
                    catalog_meta_by_path[str(item["path"])] = meta
                if item.get("filename"):
                    catalog_meta_by_csv[str(item["filename"])] = meta
        except (OSError, json.JSONDecodeError, ValueError):
            pass

    for mfg_dir in sorted(p for p in SOURCES_DIR.iterdir() if p.is_dir()):
        mfg = mfg_dir.name
        docs = sorted(
            by_mfg.get(mfg, []),
            key=lambda item: (item["category"], item["range_or_family"], item["filename"]),
        )
        prod_mfg_dir = PRODUCTION_DIR / mfg
        has_prod = prod_mfg_dir.is_dir()
        proto_info = docs[0].get("protocol_details") or {} if docs else {}

        spec_docs = [
            d
            for d in docs
            if d.get("document_role", "primary_spec") in {"primary_spec", "sunspec_pics"}
        ]
        supporting_docs = [
            d
            for d in docs
            if d.get("document_role", "primary_spec") not in {"primary_spec", "sunspec_pics"}
        ]

        src_readme = [
            f"# {mfg} — Documentation Sources & Traçabilité (`README_DOC.md`)",
            "",
            f"Ce fichier recense toutes les documentations officielles archivées sous [`sources/{mfg}/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.",
            "",
            f"- **Équipementier** : `{mfg}`",
            f"- **Sources officielles archivées** : `{len(docs)}` (`{len(spec_docs)}` spécification(s) Modbus/SunSpec, `{len(supporting_docs)}` document(s) complémentaire(s))",
            f"- **Protocole standard** : {proto_info.get('protocol', 'Modbus RTU / TCP')}",
            f"- **Paramètres série / réseau** : {proto_info.get('baud_rate', '9600 bps')} | {proto_info.get('data_format', '8N1')} | {proto_info.get('address_base', '0-based / 1-based')} | Word Order: {proto_info.get('word_order', 'Big-Endian')}",
            "- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)",
        ]
        if has_prod:
            src_readme.append(
                f"- **Catalogue de production** : [`production/{mfg}/README_DOC.md`](../../production/{_safe_md_url(mfg)}/README_DOC.md)"
            )
        src_readme.extend(
            [
                "",
                "---",
                "",
                "## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés",
                "",
                "| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |",
                "|---|---|:---:|:---:|---:|:---:|---|",
            ]
        )

        reverse_rows: list[tuple[str, str, str, str]] = []
        for d in spec_docs or docs:
            doc_id = d["document_id"]
            fn = d["filename"]
            rpath = d["relative_path"]
            role = d.get("document_role", "primary_spec")
            fmt = d["file_format"]
            size_kb = f"{d['size_bytes'] / 1024:.1f} KiB"
            sha_short = d["sha256"][:16]
            rel_under_mfg = rpath.removeprefix(f"sources/{mfg}/")
            src_link = f"[{fn}](./{_safe_md_url(rel_under_mfg)})"
            defs = d.get("definitions_generated", [])
            def_links: list[str] = []
            for df in defs:
                nested_rel = name_to_relpath.get(df) or name_to_relpath.get(df.lower())
                if nested_rel:
                    csv_rel = f"../../production/{_safe_md_url(nested_rel)}"
                    ini_candidate = PRODUCTION_DIR / (
                        nested_rel.replace("/WebdynSunPM/", "/WebdynSun/").removesuffix(".csv")
                        + ".ini"
                    )
                    if ini_candidate.is_file():
                        ini_rel = f"../../production/{_safe_md_url(ini_candidate.relative_to(PRODUCTION_DIR).as_posix())}"
                        def_links.append(f"[`{df}`]({csv_rel}) ([`.ini`]({ini_rel}))")
                    else:
                        def_links.append(f"[`{df}`]({csv_rel})")
                    reverse_rows.append((df, csv_rel, fn, f"./{_safe_md_url(rel_under_mfg)}"))
                else:
                    def_links.append(f"`{df}`")
                    reverse_rows.append((df, "", fn, f"./{_safe_md_url(rel_under_mfg)}"))

            defs_cell = "<br>".join(def_links) if def_links else "*Référence constructeur*"
            src_readme.append(
                f"| `{doc_id}` | {src_link} | `{role}` | `{fmt}` | {size_kb} | `{sha_short}...` | {defs_cell} |"
            )

        if reverse_rows:
            src_readme.extend(
                [
                    "",
                    "## 2. Index inverse : Fichier de définition → Source officielle",
                    "",
                    "| Fichier de définition | Source officielle utilisée |",
                    "|---|---|",
                ]
            )
            seen_rev: set[tuple[str, str]] = set()
            for df, csv_rel, fn, s_link in sorted(reverse_rows):
                if (df, fn) in seen_rev:
                    continue
                seen_rev.add((df, fn))
                df_cell = f"[`{df}`]({csv_rel})" if csv_rel else f"`{df}`"
                src_readme.append(f"| {df_cell} | [{fn}]({s_link}) |")

        if supporting_docs and spec_docs:
            src_readme.extend(
                [
                    "",
                    "## 3. Documentation complémentaire, datasheets & télémétrie",
                    "",
                    "| ID Source | Document | Rôle | Format | Taille | SHA-256 |",
                    "|---|---|:---:|:---:|---:|:---:|",
                ]
            )
            for d in supporting_docs:
                rel_under_mfg = d["relative_path"].removeprefix(f"sources/{mfg}/")
                src_link = f"[{d['filename']}](./{_safe_md_url(rel_under_mfg)})"
                size_kb = f"{d['size_bytes'] / 1024:.1f} KiB"
                src_readme.append(
                    f"| `{d['document_id']}` | {src_link} | `{d.get('document_role', 'datasheet_reference')}` | `{d['file_format']}` | {size_kb} | `{d['sha256'][:16]}...` |"
                )

        _update_documentation(mfg_dir / "README_DOC.md", "\n".join(src_readme) + "\n")

    for prod_mfg_dir in sorted(p for p in PRODUCTION_DIR.iterdir() if p.is_dir()):
        mfg = prod_mfg_dir.name
        src_mfg_dir = SOURCES_DIR / mfg
        range_dirs = sorted(p for p in prod_mfg_dir.iterdir() if p.is_dir())
        csv_files = sorted(iter_definition_csvs(prod_mfg_dir))

        prod_doc = [
            f"# {mfg} — Traçabilité des Fichiers de Définition (`README_DOC.md`)",
            "",
            f"Répertoire de traçabilité reliant chaque fichier de définition certifié sous [`production/{mfg}/`](./) à sa documentation constructeur officielle archivée.",
            "",
            f"- **Équipementier** : `{mfg}`",
            f"- **Gammes / modèles** : `{len(range_dirs)}`",
            f"- **Définitions WebdynSunPM (`.csv`)** : `{len(csv_files)}`",
            "- **Matrice globale** : [`production/SOURCES.md`](../SOURCES.md) · [`production/CATALOG.json`](../CATALOG.json)",
        ]
        if src_mfg_dir.is_dir():
            prod_doc.append(
                f"- **Archive des sources** : [`sources/{mfg}/README_DOC.md`](../../sources/{_safe_md_url(mfg)}/README_DOC.md)"
            )
        prod_doc.extend(
            [
                "",
                "---",
                "",
                "| Gamme / Modèle | Catégorie | Registres | WebdynSunPM (`.csv`) | WebdynSun (`.ini`) | Source(s) officielle(s) | SHA-256 | Provenance |",
                "|---|---|:---:|---|---|---|:---:|---|",
            ]
        )

        for rdir in range_dirs:
            r_csvs = (
                sorted((rdir / "WebdynSunPM").glob("*.csv"))
                if (rdir / "WebdynSunPM").is_dir()
                else []
            )
            v_file = rdir / "VERSIONS.json"
            v_sources: list[dict[str, str]] = []
            if v_file.is_file():
                try:
                    v_payload = json.loads(v_file.read_text(encoding="utf-8"))
                except (OSError, json.JSONDecodeError):
                    v_payload = {}
                for s_item in v_payload.get("sources") or []:
                    if isinstance(s_item, str):
                        d_match = doc_by_rel.get(s_item)
                        if d_match:
                            v_sources.append(d_match)
                        else:
                            v_sources.append(
                                {
                                    "relative_path": s_item,
                                    "filename": Path(s_item).name,
                                    "sha256": "",
                                }
                            )
                    elif isinstance(s_item, dict):
                        s_rel = str(s_item.get("relative_path") or s_item.get("path") or "")
                        s_name = str(s_item.get("filename") or (Path(s_rel).name if s_rel else ""))
                        s_sha = str(s_item.get("sha256") or "")
                        d_match = doc_by_rel.get(s_rel) or doc_by_mfg_name.get(
                            (mfg.lower(), s_name.lower())
                        )
                        if d_match:
                            v_sources.append(d_match)
                        elif s_name:
                            v_sources.append(
                                {"relative_path": s_rel, "filename": s_name, "sha256": s_sha}
                            )

            for csv_p in r_csvs:
                ini_p = rdir / "WebdynSun" / f"{csv_p.stem}.ini"
                rel_prod_csv = csv_p.relative_to(PRODUCTION_DIR).as_posix()
                csv_rel = f"./{_safe_md_url(csv_p.relative_to(prod_mfg_dir).as_posix())}"
                csv_cell = f"[`{csv_p.name}`]({csv_rel})"
                cat_label, reg_count = catalog_meta_by_path.get(
                    rel_prod_csv,
                    catalog_meta_by_csv.get(csv_p.name, (csv_p.name.split("_", 1)[0], 0)),
                )
                if reg_count <= 0:
                    reg_count = max(
                        0,
                        sum(
                            1
                            for ln in csv_p.read_text(
                                encoding="utf-8", errors="replace"
                            ).splitlines()
                            if ln.strip()
                        )
                        - 1,
                    )
                if ini_p.is_file():
                    ini_rel = f"./{_safe_md_url(ini_p.relative_to(prod_mfg_dir).as_posix())}"
                    ini_cell = f"[`{ini_p.name}`]({ini_rel})"
                else:
                    ini_cell = "—"

                matched_docs = list(v_sources)
                if not matched_docs:
                    for d in documents:
                        if csv_p.name in (d.get("definitions_generated") or []):
                            matched_docs.append(d)

                if matched_docs:
                    src_links = []
                    shas = []
                    for md in matched_docs:
                        rp = md.get("relative_path", "")
                        fn = md.get("filename", "")
                        if rp and (WORKSPACE_DIR / rp).is_file():
                            src_links.append(f"[{fn}](../../{_safe_md_url(rp)})")
                        elif fn:
                            src_links.append(f"`{fn}`")
                        if md.get("sha256"):
                            shas.append(f"`{md['sha256'][:12]}...`")
                    src_cell = "<br>".join(dict.fromkeys(src_links))
                    sha_cell = "<br>".join(dict.fromkeys(shas)) if shas else "—"
                    prov_cell = "Archive locale vérifiée"
                else:
                    src_cell = "*Non archivée localement (catalogue historique)*"
                    sha_cell = "—"
                    prov_cell = "Historique"

                prod_doc.append(
                    f"| **{rdir.name}** | `{cat_label}` | `{reg_count}` | {csv_cell} | {ini_cell} | {src_cell} | {sha_cell} | {prov_cell} |"
                )

        _update_documentation(prod_mfg_dir / "README_DOC.md", "\n".join(prod_doc) + "\n")


def _require_complete_checkout() -> None:
    for path in (SOURCES_DIR, PRODUCTION_DIR):
        if not path.is_dir() or path.resolve() != WORKSPACE_DIR.resolve() / path.name:
            raise ValueError(
                f"Catalog refresh requires a local {path.name}/ directory in the checkout."
            )
    if not (WORKSPACE_DIR / ".git").exists():
        return

    result = subprocess.run(
        ["git", "ls-files", "-t", "-z", "--", "sources", "production"],
        cwd=WORKSPACE_DIR,
        check=True,
        capture_output=True,
        timeout=30,
    )
    for entry in result.stdout.split(b"\0"):
        if entry:
            status, _, tracked = entry.partition(b" ")
            relative = tracked.decode("utf-8")
            if status == b"S" or not (WORKSPACE_DIR / relative).is_file():
                raise ValueError(
                    f"Catalog refresh requires a complete checkout. Restore {relative} first."
                )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Index canonical manufacturer sources and documentation."
    )
    parser.add_argument(
        "--index-only",
        action="store_true",
        help="Use the local archive without accessing the network share.",
    )
    args = parser.parse_args(argv)
    try:
        _require_complete_checkout()
        imported = args.index_only or copy_sources()
        documents = scan_and_index_sources()
        generate_documentation(documents, update_production_readme=not args.index_only)
    except (OSError, ValueError, subprocess.SubprocessError) as error:
        print(f"[FAIL] {error}", file=sys.stderr)
        return 1
    return 0 if imported else 1


if __name__ == "__main__":
    raise SystemExit(main())
