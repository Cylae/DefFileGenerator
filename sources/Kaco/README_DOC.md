# Kaco — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Kaco/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Kaco`
- **Sources officielles archivées** : `6` (`6` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / SunSpec (FC 03, 04, 16)
- **Paramètres série / réseau** : 9600, 19200 bps (RS485) / SunSpec TCP 502 | 8 data bits, None parity, 1 stop bit | 0-based / SunSpec 40000.. | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Kaco/README_DOC.md`](../../production/Kaco/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-KAC-001` | [APL_Modbus-Protocol_12_220315_en.pdf](./APL_Modbus-Protocol_12_220315_en.pdf) | `primary_spec` | `PDF` | 3363.1 KiB | `81ce778eeef4ac47...` | *Référence constructeur* |
| `SRC-KAC-002` | [APL_RS485protocol_KACO_Communication between inverter and data logger_en_211209.pdf](./APL_RS485protocol_KACO_Communication%20between%20inverter%20and%20data%20logger_en_211209.pdf) | `primary_spec` | `PDF` | 687.8 KiB | `dbaf16843ec7eac9...` | [`INV_Kaco_SunSpec_inverter_Generic.csv`](../../production/Kaco/SunSpec_inverter/WebdynSunPM/INV_Kaco_SunSpec_inverter_Generic.csv) ([`.ini`](../../production/Kaco/SunSpec_inverter/WebdynSun/INV_Kaco_SunSpec_inverter_Generic.ini)) |
| `SRC-KAC-003` | [NX1 Modbus.pdf](./NX1%20Modbus.pdf) | `primary_spec` | `PDF` | 545.6 KiB | `c094fa0d55159547...` | [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](../../production/Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv) ([`.ini`](../../production/Kaco/NX1-NX3_Modbus/WebdynSun/INV_Kaco_NX1-NX3_Modbus_Generic.ini))<br>[`INV_Kaco_NX1-NX3_Series_Generic.csv`](../../production/Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv) ([`.ini`](../../production/Kaco/NX1-NX3_Series/WebdynSun/INV_Kaco_NX1-NX3_Series_Generic.ini))<br>[`INV_Kaco_NX1_Generic.csv`](../../production/Kaco/NX1/WebdynSunPM/INV_Kaco_NX1_Generic.csv) ([`.ini`](../../production/Kaco/NX1/WebdynSun/INV_Kaco_NX1_Generic.ini)) |
| `SRC-KAC-004` | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) | `sunspec_pics` | `XLSX` | 57.0 KiB | `ac7190aca7aec508...` | [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](../../production/Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv) ([`.ini`](../../production/Kaco/NX1-NX3_Modbus/WebdynSun/INV_Kaco_NX1-NX3_Modbus_Generic.ini))<br>[`INV_Kaco_NX1-NX3_Series_Generic.csv`](../../production/Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv) ([`.ini`](../../production/Kaco/NX1-NX3_Series/WebdynSun/INV_Kaco_NX1-NX3_Series_Generic.ini))<br>[`INV_Kaco_NX3_G2_G3_Controls.csv`](../../production/Kaco/NX3_G2_G3_Controls/WebdynSunPM/INV_Kaco_NX3_G2_G3_Controls.csv) ([`.ini`](../../production/Kaco/NX3_G2_G3_Controls/WebdynSun/INV_Kaco_NX3_G2_G3_Controls.ini))<br>[`INV_Kaco_NX3_G2_G3_SunSpec.csv`](../../production/Kaco/NX3_G2_G3_SunSpec/WebdynSunPM/INV_Kaco_NX3_G2_G3_SunSpec.csv) ([`.ini`](../../production/Kaco/NX3_G2_G3_SunSpec/WebdynSun/INV_Kaco_NX3_G2_G3_SunSpec.ini))<br>[`INV_Kaco_NX3_G2_Generic.csv`](../../production/Kaco/NX3_G2/WebdynSunPM/INV_Kaco_NX3_G2_Generic.csv) ([`.ini`](../../production/Kaco/NX3_G2/WebdynSun/INV_Kaco_NX3_G2_Generic.ini))<br>[`OTH_Kaco_SUNSPEC_NX3_Generic.csv`](../../production/Kaco/SUNSPEC_NX3/WebdynSunPM/OTH_Kaco_SUNSPEC_NX3_Generic.csv) ([`.ini`](../../production/Kaco/SUNSPEC_NX3/WebdynSun/OTH_Kaco_SUNSPEC_NX3_Generic.ini)) |
| `SRC-KAC-005` | [sunspec_information_model_reference.xlsx](./sunspec_information_model_reference.xlsx) | `sunspec_pics` | `XLSX` | 345.3 KiB | `4562ec163aedc995...` | [`INV_Kaco_sunspec_information_Generic.csv`](../../production/Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) ([`.ini`](../../production/Kaco/sunspec_information/WebdynSun/INV_Kaco_sunspec_information_Generic.ini)) |
| `SRC-KAC-006` | [sunspec_information_model_reference_kaco.xlsx](./sunspec_information_model_reference_kaco.xlsx) | `sunspec_pics` | `XLSX` | 20.3 KiB | `8c5ec06241d935e2...` | [`INV_Kaco_sunspec_information_Generic.csv`](../../production/Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) ([`.ini`](../../production/Kaco/sunspec_information/WebdynSun/INV_Kaco_sunspec_information_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](../../production/Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv) | [NX1 Modbus.pdf](./NX1%20Modbus.pdf) |
| [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](../../production/Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
| [`INV_Kaco_NX1-NX3_Series_Generic.csv`](../../production/Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv) | [NX1 Modbus.pdf](./NX1%20Modbus.pdf) |
| [`INV_Kaco_NX1-NX3_Series_Generic.csv`](../../production/Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
| [`INV_Kaco_NX1_Generic.csv`](../../production/Kaco/NX1/WebdynSunPM/INV_Kaco_NX1_Generic.csv) | [NX1 Modbus.pdf](./NX1%20Modbus.pdf) |
| [`INV_Kaco_NX3_G2_G3_Controls.csv`](../../production/Kaco/NX3_G2_G3_Controls/WebdynSunPM/INV_Kaco_NX3_G2_G3_Controls.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
| [`INV_Kaco_NX3_G2_G3_SunSpec.csv`](../../production/Kaco/NX3_G2_G3_SunSpec/WebdynSunPM/INV_Kaco_NX3_G2_G3_SunSpec.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
| [`INV_Kaco_NX3_G2_Generic.csv`](../../production/Kaco/NX3_G2/WebdynSunPM/INV_Kaco_NX3_G2_Generic.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
| [`INV_Kaco_SunSpec_inverter_Generic.csv`](../../production/Kaco/SunSpec_inverter/WebdynSunPM/INV_Kaco_SunSpec_inverter_Generic.csv) | [APL_RS485protocol_KACO_Communication between inverter and data logger_en_211209.pdf](./APL_RS485protocol_KACO_Communication%20between%20inverter%20and%20data%20logger_en_211209.pdf) |
| [`INV_Kaco_sunspec_information_Generic.csv`](../../production/Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) | [sunspec_information_model_reference.xlsx](./sunspec_information_model_reference.xlsx) |
| [`INV_Kaco_sunspec_information_Generic.csv`](../../production/Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) | [sunspec_information_model_reference_kaco.xlsx](./sunspec_information_model_reference_kaco.xlsx) |
| [`OTH_Kaco_SUNSPEC_NX3_Generic.csv`](../../production/Kaco/SUNSPEC_NX3/WebdynSunPM/OTH_Kaco_SUNSPEC_NX3_Generic.csv) | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](./SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) |
