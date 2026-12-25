# SAJ — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/SAJ/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `SAJ`
- **Sources officielles archivées** : `6` (`5` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based (Registers 0x3000.. / 0x4000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/SAJ/README_DOC.md`](../../production/SAJ/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SAJ-002` | [H2-3~6K-S2 single phase communication protocol -2022.12.02-EN.pdf](./H2-3~6K-S2%20single%20phase%20communication%20protocol%20-2022.12.02-EN.pdf) | `primary_spec` | `PDF` | 1426.4 KiB | `5a07485335e123aa...` | [`INV_SAJ_H2_3_6K_S2_Generic.csv`](../../production/SAJ/H2_3_6K_S2/WebdynSunPM/INV_SAJ_H2_3_6K_S2_Generic.csv) ([`.ini`](../../production/SAJ/H2_3_6K_S2/WebdynSun/INV_SAJ_H2_3_6K_S2_Generic.ini)) |
| `SRC-SAJ-003` | [Modbus protocol for SAJ CM2-EMS Module-EN-2026.02.xlsx](./Modbus%20protocol%20for%20SAJ%20CM2-EMS%20Module-EN-2026.02.xlsx) | `primary_spec` | `XLSX` | 35.9 KiB | `7ff9d0ae06b337a3...` | [`OTH_SAJ_CM2-_Generic.csv`](../../production/SAJ/CM2-/WebdynSunPM/OTH_SAJ_CM2-_Generic.csv) ([`.ini`](../../production/SAJ/CM2-/WebdynSun/OTH_SAJ_CM2-_Generic.ini)) |
| `SRC-SAJ-004` | [SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf](./SAJ_MODBUS-communication%20protocol-R5R6C6%20V7.2%20%28004%29.pdf) | `primary_spec` | `PDF` | 1043.2 KiB | `05f83b64cf6a23f1...` | [`INV_SAJ_PLUS_R5_Generic.csv`](../../production/SAJ/PLUS_R5/WebdynSunPM/INV_SAJ_PLUS_R5_Generic.csv) ([`.ini`](../../production/SAJ/PLUS_R5/WebdynSun/INV_SAJ_PLUS_R5_Generic.ini))<br>[`INV_SAJ_R5_R6_Generic.csv`](../../production/SAJ/R5_R6/WebdynSunPM/INV_SAJ_R5_R6_Generic.csv) ([`.ini`](../../production/SAJ/R5_R6/WebdynSun/INV_SAJ_R5_R6_Generic.ini))<br>[`INV_SAJ_R6_Generic.csv`](../../production/SAJ/R6/WebdynSunPM/INV_SAJ_R6_Generic.csv) ([`.ini`](../../production/SAJ/R6/WebdynSun/INV_SAJ_R6_Generic.ini)) |
| `SRC-SAJ-005` | [Suntrio-TL Modbus protocal.pdf](./Suntrio-TL%20Modbus%20protocal.pdf) | `primary_spec` | `PDF` | 108.0 KiB | `f7d8fc69aef1826d...` | [`INV_SAJ_sunTrioTL_Generic.csv`](../../production/SAJ/sunTrioTL/WebdynSunPM/INV_SAJ_sunTrioTL_Generic.csv) ([`.ini`](../../production/SAJ/sunTrioTL/WebdynSun/INV_SAJ_sunTrioTL_Generic.ini)) |
| `SRC-SAJ-006` | [Sununo Plus User Manual-2020-9-08 V0.2.pdf](./Sununo%20Plus%20User%20Manual-2020-9-08%20V0.2.pdf) | `primary_spec` | `PDF` | 1662.6 KiB | `a05221fc6b0e5343...` | [`INV_SAJ_SunUno-Trio_Generic.csv`](../../production/SAJ/SunUno-Trio/WebdynSunPM/INV_SAJ_SunUno-Trio_Generic.csv) ([`.ini`](../../production/SAJ/SunUno-Trio/WebdynSun/INV_SAJ_SunUno-Trio_Generic.ini))<br>[`INV_SAJ_Sununo_Plus_Generic.csv`](../../production/SAJ/Sununo_Plus/WebdynSunPM/INV_SAJ_Sununo_Plus_Generic.csv) ([`.ini`](../../production/SAJ/Sununo_Plus/WebdynSun/INV_SAJ_Sununo_Plus_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_SAJ_H2_3_6K_S2_Generic.csv`](../../production/SAJ/H2_3_6K_S2/WebdynSunPM/INV_SAJ_H2_3_6K_S2_Generic.csv) | [H2-3~6K-S2 single phase communication protocol -2022.12.02-EN.pdf](./H2-3~6K-S2%20single%20phase%20communication%20protocol%20-2022.12.02-EN.pdf) |
| [`INV_SAJ_PLUS_R5_Generic.csv`](../../production/SAJ/PLUS_R5/WebdynSunPM/INV_SAJ_PLUS_R5_Generic.csv) | [SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf](./SAJ_MODBUS-communication%20protocol-R5R6C6%20V7.2%20%28004%29.pdf) |
| [`INV_SAJ_R5_R6_Generic.csv`](../../production/SAJ/R5_R6/WebdynSunPM/INV_SAJ_R5_R6_Generic.csv) | [SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf](./SAJ_MODBUS-communication%20protocol-R5R6C6%20V7.2%20%28004%29.pdf) |
| [`INV_SAJ_R6_Generic.csv`](../../production/SAJ/R6/WebdynSunPM/INV_SAJ_R6_Generic.csv) | [SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf](./SAJ_MODBUS-communication%20protocol-R5R6C6%20V7.2%20%28004%29.pdf) |
| [`INV_SAJ_SunUno-Trio_Generic.csv`](../../production/SAJ/SunUno-Trio/WebdynSunPM/INV_SAJ_SunUno-Trio_Generic.csv) | [Sununo Plus User Manual-2020-9-08 V0.2.pdf](./Sununo%20Plus%20User%20Manual-2020-9-08%20V0.2.pdf) |
| [`INV_SAJ_Sununo_Plus_Generic.csv`](../../production/SAJ/Sununo_Plus/WebdynSunPM/INV_SAJ_Sununo_Plus_Generic.csv) | [Sununo Plus User Manual-2020-9-08 V0.2.pdf](./Sununo%20Plus%20User%20Manual-2020-9-08%20V0.2.pdf) |
| [`INV_SAJ_sunTrioTL_Generic.csv`](../../production/SAJ/sunTrioTL/WebdynSunPM/INV_SAJ_sunTrioTL_Generic.csv) | [Suntrio-TL Modbus protocal.pdf](./Suntrio-TL%20Modbus%20protocal.pdf) |
| [`OTH_SAJ_CM2-_Generic.csv`](../../production/SAJ/CM2-/WebdynSunPM/OTH_SAJ_CM2-_Generic.csv) | [Modbus protocol for SAJ CM2-EMS Module-EN-2026.02.xlsx](./Modbus%20protocol%20for%20SAJ%20CM2-EMS%20Module-EN-2026.02.xlsx) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-SAJ-001` | [CM2 Smart CI BESS Datasheet-New-EN.pdf](./CM2%20Smart%20CI%20BESS%20Datasheet-New-EN.pdf) | `datasheet_reference` | `PDF` | 1515.6 KiB | `15489da578601277...` |
