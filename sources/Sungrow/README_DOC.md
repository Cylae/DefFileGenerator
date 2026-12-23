# Sungrow — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Sungrow/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Sungrow`
- **Sources officielles archivées** : `8`
- **Protocole standard** : Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit | 1-based / Register 5000.. / 13000.. | Word Order: Big-Endian / SunSpec
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Sungrow/README_DOC.md`](../../production/Sungrow/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-SUN-001` | [Modbus Protocol for PV Combiner Box with 24 Inputs V1.7.0.2-2017.10.23 EN.pdf](./Modbus%20Protocol%20for%20PV%20Combiner%20Box%20with%2024%20Inputs%20V1.7.0.2-2017.10.23%20EN.pdf) | `PDF` | 315.5 KiB | `33893c6e8ce64914...` | [`INV_Sungrow_PVCombinerBox_Generic.csv`](../../production/Sungrow/PVCombinerBox/WebdynSunPM/INV_Sungrow_PVCombinerBox_Generic.csv) ([`.ini`](../../production/Sungrow/PVCombinerBox/WebdynSun/INV_Sungrow_PVCombinerBox_Generic.ini)) |
| `SRC-SUN-002` | [TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN.pdf](./TI_20210113_Logger_Communication%20Protocol_V1.0.2.5_EN.pdf) | `PDF` | 335.4 KiB | `1285718eef85bb0d...` | [`COM_Sungrow_Logger1000_3000_Generic.csv`](../../production/Sungrow/Logger1000_3000/WebdynSunPM/COM_Sungrow_Logger1000_3000_Generic.csv) ([`.ini`](../../production/Sungrow/Logger1000_3000/WebdynSun/COM_Sungrow_Logger1000_3000_Generic.ini)) |
| `SRC-SUN-003` | [TI_20240929_Communication Protocol of Residential & Commercial PV Grid-Connected Inverters_V1.1.73_EN.pdf](./TI_20240929_Communication%20Protocol%20of%20Residential%20%26%20Commercial%20PV%20Grid-Connected%20Inverters_V1.1.73_EN.pdf) | `PDF` | 1213.5 KiB | `0d179bc361f315cc...` | *Référence constructeur* |
| `SRC-SUN-004` | [TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol（P014 software version）_CN&EN.xlsx](./TI_20241202_EMS300CP_IEC104%26Modbus%20Communication%20Protocol%EF%BC%88P014%20software%20version%EF%BC%89_CN%26EN.xlsx) | `XLSX` | 232.5 KiB | `5e49ef0ec02f248d...` | [`COM_Sungrow_EMS300CP_Generic.csv`](../../production/Sungrow/EMS300CP/WebdynSunPM/COM_Sungrow_EMS300CP_Generic.csv) ([`.ini`](../../production/Sungrow/EMS300CP/WebdynSun/COM_Sungrow_EMS300CP_Generic.ini)) |
| `SRC-SUN-005` | [TI_20250620_Communication Protocol of Residential Hybrid Inverter_V1.1.9_EN.pdf](./TI_20250620_Communication%20Protocol%20of%20Residential%20Hybrid%20Inverter_V1.1.9_EN.pdf) | `PDF` | 469.0 KiB | `db6092da65a92f6b...` | *Référence constructeur* |
| `SRC-SUN-006` | [TI_20251013_LC300_IEC104 Communication Protocol_V9_EN.xlsx](./TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) | `XLSX` | 192.1 KiB | `2b48b8628879ebfa...` | [`BAT_Sungrow_LC3000_Generic.csv`](../../production/Sungrow/LC3000/WebdynSunPM/BAT_Sungrow_LC3000_Generic.csv) ([`.ini`](../../production/Sungrow/LC3000/WebdynSun/BAT_Sungrow_LC3000_Generic.ini))<br>[`COM_Sungrow_LC300_Generic.csv`](../../production/Sungrow/LC300/WebdynSunPM/COM_Sungrow_LC300_Generic.csv) ([`.ini`](../../production/Sungrow/LC300/WebdynSun/COM_Sungrow_LC300_Generic.ini))<br>[`COM_Sungrow_TI_20251013_Generic.csv`](../../production/Sungrow/TI_20251013/WebdynSunPM/COM_Sungrow_TI_20251013_Generic.csv) ([`.ini`](../../production/Sungrow/TI_20251013/WebdynSun/COM_Sungrow_TI_20251013_Generic.ini)) |
| `SRC-SUN-007` | [TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx](./TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) | `XLSX` | 250.8 KiB | `0dce735215336f75...` | [`BAT_Sungrow_LC3000_Generic.csv`](../../production/Sungrow/LC3000/WebdynSunPM/BAT_Sungrow_LC3000_Generic.csv) ([`.ini`](../../production/Sungrow/LC3000/WebdynSun/BAT_Sungrow_LC3000_Generic.ini))<br>[`COM_Sungrow_LC300_Generic.csv`](../../production/Sungrow/LC300/WebdynSunPM/COM_Sungrow_LC300_Generic.csv) ([`.ini`](../../production/Sungrow/LC300/WebdynSun/COM_Sungrow_LC300_Generic.ini))<br>[`COM_Sungrow_TI_20251013_Generic.csv`](../../production/Sungrow/TI_20251013/WebdynSunPM/COM_Sungrow_TI_20251013_Generic.csv) ([`.ini`](../../production/Sungrow/TI_20251013/WebdynSun/COM_Sungrow_TI_20251013_Generic.ini)) |
| `SRC-SUN-008` | [Value work state alarms.xlsx](./Value%20work%20state%20alarms.xlsx) | `XLSX` | 126.1 KiB | `c91918dcfaefcbde...` | [`INV_Sungrow_WORK_MODBUS_Generic.csv`](../../production/Sungrow/WORK_MODBUS/WebdynSunPM/INV_Sungrow_WORK_MODBUS_Generic.csv) ([`.ini`](../../production/Sungrow/WORK_MODBUS/WebdynSun/INV_Sungrow_WORK_MODBUS_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`BAT_Sungrow_LC3000_Generic.csv`](../../production/Sungrow/LC3000/WebdynSunPM/BAT_Sungrow_LC3000_Generic.csv) | [TI_20251013_LC300_IEC104 Communication Protocol_V9_EN.xlsx](./TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) |
| [`BAT_Sungrow_LC3000_Generic.csv`](../../production/Sungrow/LC3000/WebdynSunPM/BAT_Sungrow_LC3000_Generic.csv) | [TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx](./TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) |
| [`COM_Sungrow_EMS300CP_Generic.csv`](../../production/Sungrow/EMS300CP/WebdynSunPM/COM_Sungrow_EMS300CP_Generic.csv) | [TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol（P014 software version）_CN&EN.xlsx](./TI_20241202_EMS300CP_IEC104%26Modbus%20Communication%20Protocol%EF%BC%88P014%20software%20version%EF%BC%89_CN%26EN.xlsx) |
| [`COM_Sungrow_LC300_Generic.csv`](../../production/Sungrow/LC300/WebdynSunPM/COM_Sungrow_LC300_Generic.csv) | [TI_20251013_LC300_IEC104 Communication Protocol_V9_EN.xlsx](./TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) |
| [`COM_Sungrow_LC300_Generic.csv`](../../production/Sungrow/LC300/WebdynSunPM/COM_Sungrow_LC300_Generic.csv) | [TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx](./TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) |
| [`COM_Sungrow_Logger1000_3000_Generic.csv`](../../production/Sungrow/Logger1000_3000/WebdynSunPM/COM_Sungrow_Logger1000_3000_Generic.csv) | [TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN.pdf](./TI_20210113_Logger_Communication%20Protocol_V1.0.2.5_EN.pdf) |
| [`COM_Sungrow_TI_20251013_Generic.csv`](../../production/Sungrow/TI_20251013/WebdynSunPM/COM_Sungrow_TI_20251013_Generic.csv) | [TI_20251013_LC300_IEC104 Communication Protocol_V9_EN.xlsx](./TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) |
| [`COM_Sungrow_TI_20251013_Generic.csv`](../../production/Sungrow/TI_20251013/WebdynSunPM/COM_Sungrow_TI_20251013_Generic.csv) | [TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx](./TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) |
| [`INV_Sungrow_PVCombinerBox_Generic.csv`](../../production/Sungrow/PVCombinerBox/WebdynSunPM/INV_Sungrow_PVCombinerBox_Generic.csv) | [Modbus Protocol for PV Combiner Box with 24 Inputs V1.7.0.2-2017.10.23 EN.pdf](./Modbus%20Protocol%20for%20PV%20Combiner%20Box%20with%2024%20Inputs%20V1.7.0.2-2017.10.23%20EN.pdf) |
| [`INV_Sungrow_WORK_MODBUS_Generic.csv`](../../production/Sungrow/WORK_MODBUS/WebdynSunPM/INV_Sungrow_WORK_MODBUS_Generic.csv) | [Value work state alarms.xlsx](./Value%20work%20state%20alarms.xlsx) |
