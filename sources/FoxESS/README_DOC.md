# FoxESS — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/FoxESS/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `FoxESS`
- **Sources officielles archivées** : `14` (`9` spécification(s) Modbus/SunSpec, `5` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based (Holding Registers 30000.. / 40000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/FoxESS/README_DOC.md`](../../production/FoxESS/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-FOX-004` | [FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf](./FoxESS%20Modbus%20Protocol--20260701%20%28V1.05.05.00%29.pdf) | `primary_spec` | `PDF` | 2160.7 KiB | `2b1642aa345db58c...` | [`INV_FoxESS_Commercial_V1_05_Generic.csv`](../../production/FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv) ([`.ini`](../../production/FoxESS/Commercial_V1_05/WebdynSun/INV_FoxESS_Commercial_V1_05_Generic.ini)) |
| `SRC-FOX-005` | [FoxESS RSeries xml file.xml](./FoxESS%20RSeries%20xml%20file.xml) | `primary_spec` | `XML` | 79.4 KiB | `1c694144110cb349...` | *Référence constructeur* |
| `SRC-FOX-007` | [FoxESS_Modbus_Protocol_V1.05.04.00.pdf](./FoxESS_Modbus_Protocol_V1.05.04.00.pdf) | `primary_spec` | `PDF` | 2043.0 KiB | `9eb12cd268a56068...` | *Référence constructeur* |
| `SRC-FOX-008` | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) | `primary_spec` | `PDF` | 7088.5 KiB | `6c74e049e49c9b28...` | [`BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv`](../../production/FoxESS/Battery_HV_ECS_EP_Mira/WebdynSunPM/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv) ([`.ini`](../../production/FoxESS/Battery_HV_ECS_EP_Mira/WebdynSun/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.ini))<br>[`BAT_FoxESS_G_MAX_Generic.csv`](../../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) ([`.ini`](../../production/FoxESS/G_MAX/WebdynSun/BAT_FoxESS_G_MAX_Generic.ini))<br>[`INV_FoxESS_Commercial_V1_05_Generic.csv`](../../production/FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv) ([`.ini`](../../production/FoxESS/Commercial_V1_05/WebdynSun/INV_FoxESS_Commercial_V1_05_Generic.ini))<br>[`INV_FoxESS_H1_G1_AC1_Generic.csv`](../../production/FoxESS/H1_G1_AC1/WebdynSunPM/INV_FoxESS_H1_G1_AC1_Generic.csv) ([`.ini`](../../production/FoxESS/H1_G1_AC1/WebdynSun/INV_FoxESS_H1_G1_AC1_Generic.ini))<br>[`INV_FoxESS_H1_G2_P1_Generic.csv`](../../production/FoxESS/H1_G2_P1/WebdynSunPM/INV_FoxESS_H1_G2_P1_Generic.csv) ([`.ini`](../../production/FoxESS/H1_G2_P1/WebdynSun/INV_FoxESS_H1_G2_P1_Generic.ini))<br>[`INV_FoxESS_H3_Generic.csv`](../../production/FoxESS/H3/WebdynSunPM/INV_FoxESS_H3_Generic.csv) ([`.ini`](../../production/FoxESS/H3/WebdynSun/INV_FoxESS_H3_Generic.ini))<br>[`INV_FoxESS_P3_H3_Pro_Generic.csv`](../../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) ([`.ini`](../../production/FoxESS/P3_H3_Pro/WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini))<br>[`INV_FoxESS_P3_H3_Smart_Common_Generic.csv`](../../production/FoxESS/P3_H3_Smart_Common/WebdynSunPM/INV_FoxESS_P3_H3_Smart_Common_Generic.csv) ([`.ini`](../../production/FoxESS/P3_H3_Smart_Common/WebdynSun/INV_FoxESS_P3_H3_Smart_Common_Generic.ini))<br>[`INV_FoxESS_R_Series_Generic.csv`](../../production/FoxESS/R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv) ([`.ini`](../../production/FoxESS/R_Series/WebdynSun/INV_FoxESS_R_Series_Generic.ini))<br>[`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) ([`.ini`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSun/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.ini)) |
| `SRC-FOX-009` | [G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx](./G-MAX%20Communication%20Protocol%20modbusTcp-EN-20250425%281%29.xlsx) | `primary_spec` | `XLSX` | 154.3 KiB | `e5f95ce99f907db0...` | [`BAT_FoxESS_G_MAX_Generic.csv`](../../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) ([`.ini`](../../production/FoxESS/G_MAX/WebdynSun/BAT_FoxESS_G_MAX_Generic.ini))<br>[`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) ([`.ini`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSun/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.ini)) |
| `SRC-FOX-010` | [R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514).pdf](./R%26V%26H3plus%26GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08%2820260514%29.pdf) | `sunspec_pics` | `PDF` | 14578.7 KiB | `3ffe46e16904c7dd...` | [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) ([`.ini`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSun/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.ini)) |
| `SRC-FOX-011` | [RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md](./RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md) | `primary_spec` | `MD` | 5.2 KiB | `9fb69927dda4a1a4...` | [`INV_FoxESS_P3_H3_Pro_Generic.csv`](../../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) ([`.ini`](../../production/FoxESS/P3_H3_Pro/WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini)) |
| `SRC-FOX-012` | [RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf](./RSeries%20-%20Sunspec_Modbus_FOXESS_V1.06.pdf) | `sunspec_pics` | `PDF` | 520.8 KiB | `4c347d2a950f2b60...` | [`INV_FoxESS_R_Series_Generic.csv`](../../production/FoxESS/R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv) ([`.ini`](../../production/FoxESS/R_Series/WebdynSun/INV_FoxESS_R_Series_Generic.ini)) |
| `SRC-FOX-013` | [RVH3plus- Sunspec_Modbus_FOXESS_V1.07(20250909).pdf](./RVH3plus-%20Sunspec_Modbus_FOXESS_V1.07%2820250909%29.pdf) | `sunspec_pics` | `PDF` | 316.0 KiB | `0053358acd70b557...` | *Référence constructeur* |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv`](../../production/FoxESS/Battery_HV_ECS_EP_Mira/WebdynSunPM/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`BAT_FoxESS_G_MAX_Generic.csv`](../../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`BAT_FoxESS_G_MAX_Generic.csv`](../../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) | [G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx](./G-MAX%20Communication%20Protocol%20modbusTcp-EN-20250425%281%29.xlsx) |
| [`INV_FoxESS_Commercial_V1_05_Generic.csv`](../../production/FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv) | [FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf](./FoxESS%20Modbus%20Protocol--20260701%20%28V1.05.05.00%29.pdf) |
| [`INV_FoxESS_Commercial_V1_05_Generic.csv`](../../production/FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_H1_G1_AC1_Generic.csv`](../../production/FoxESS/H1_G1_AC1/WebdynSunPM/INV_FoxESS_H1_G1_AC1_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_H1_G2_P1_Generic.csv`](../../production/FoxESS/H1_G2_P1/WebdynSunPM/INV_FoxESS_H1_G2_P1_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_H3_Generic.csv`](../../production/FoxESS/H3/WebdynSunPM/INV_FoxESS_H3_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_P3_H3_Pro_Generic.csv`](../../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_P3_H3_Pro_Generic.csv`](../../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) | [RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md](./RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md) |
| [`INV_FoxESS_P3_H3_Smart_Common_Generic.csv`](../../production/FoxESS/P3_H3_Smart_Common/WebdynSunPM/INV_FoxESS_P3_H3_Smart_Common_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_R_Series_Generic.csv`](../../production/FoxESS/R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_R_Series_Generic.csv`](../../production/FoxESS/R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv) | [RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf](./RSeries%20-%20Sunspec_Modbus_FOXESS_V1.06.pdf) |
| [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | [Fox_ESS_MQ2200_User_Manual.pdf](./Fox_ESS_MQ2200_User_Manual.pdf) |
| [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | [G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx](./G-MAX%20Communication%20Protocol%20modbusTcp-EN-20250425%281%29.xlsx) |
| [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | [R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514).pdf](./R%26V%26H3plus%26GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08%2820260514%29.pdf) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-FOX-001` | [EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf](./EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf) | `datasheet_reference` | `PDF` | 575.9 KiB | `82313f3005e103e5...` |
| `SRC-FOX-002` | [EN-V-VL-Series-User-Manual-V1.3.pdf](./EN-V-VL-Series-User-Manual-V1.3.pdf) | `datasheet_reference` | `PDF` | 2914.9 KiB | `f095aa9552d3c65b...` |
| `SRC-FOX-003` | [FR-R-Series-Datasheet-4.20.pdf](./FR-R-Series-Datasheet-4.20.pdf) | `datasheet_reference` | `PDF` | 340.4 KiB | `7386c63d3c1500ab...` |
| `SRC-FOX-006` | [FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf](./FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf) | `datasheet_reference` | `PDF` | 218.8 KiB | `88854af0b5861fdf...` |
| `SRC-FOX-014` | [foxess_modbus_upstream_reference.json](./foxess_modbus_upstream_reference.json) | `datasheet_reference` | `JSON` | 180.3 KiB | `946005c670dec3d5...` |
