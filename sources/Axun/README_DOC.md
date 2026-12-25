# Axun — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Axun/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Axun`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Axun/README_DOC.md`](../../production/Axun/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-AXU-001` | [SunSpec_Model_101_Inverter_SinglePhase.json](./SunSpec_Model_101_Inverter_SinglePhase.json) | `sunspec_pics` | `JSON` | 13.6 KiB | `9d223f5e09734c70...` | [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) ([`.ini`](../../production/Axun/SunSpecInformationModelReference/WebdynSun/OTH_Axun_SunSpecInformationModelReference_Generic.ini)) |
| `SRC-AXU-002` | [SunSpec_Model_103_Inverter_ThreePhase.json](./SunSpec_Model_103_Inverter_ThreePhase.json) | `sunspec_pics` | `JSON` | 13.8 KiB | `5b5dd26a9cb8058e...` | [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) ([`.ini`](../../production/Axun/SunSpecInformationModelReference/WebdynSun/OTH_Axun_SunSpecInformationModelReference_Generic.ini)) |
| `SRC-AXU-003` | [SunSpec_Model_1_Common.json](./SunSpec_Model_1_Common.json) | `sunspec_pics` | `JSON` | 3.3 KiB | `04af1c080d2fe21c...` | [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) ([`.ini`](../../production/Axun/SunSpecInformationModelReference/WebdynSun/OTH_Axun_SunSpecInformationModelReference_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) | [SunSpec_Model_101_Inverter_SinglePhase.json](./SunSpec_Model_101_Inverter_SinglePhase.json) |
| [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) | [SunSpec_Model_103_Inverter_ThreePhase.json](./SunSpec_Model_103_Inverter_ThreePhase.json) |
| [`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](../../production/Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) | [SunSpec_Model_1_Common.json](./SunSpec_Model_1_Common.json) |
