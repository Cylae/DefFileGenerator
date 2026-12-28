# Weidmuller — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Weidmuller/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Weidmuller`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Weidmuller/README_DOC.md`](../../production/Weidmuller/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-WEI-001` | [2576780000_00_02-2018_MAN_EM_610_EN.pdf](./2576780000_00_02-2018_MAN_EM_610_EN.pdf) | `primary_spec` | `PDF` | 5503.0 KiB | `ee5fa017d9ce1ece...` | [`MET_Weidmuller_610_Generic.csv`](../../production/Weidmuller/610/WebdynSunPM/MET_Weidmuller_610_Generic.csv) ([`.ini`](../../production/Weidmuller/610/WebdynSun/MET_Weidmuller_610_Generic.ini)) |
| `SRC-WEI-002` | [Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf](./Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf) | `primary_spec` | `PDF` | 2675.8 KiB | `c19a248bd9c009e8...` | [`OTH_Weidmuller_Transclinic_Generic.csv`](../../production/Weidmuller/Transclinic/WebdynSunPM/OTH_Weidmuller_Transclinic_Generic.csv) ([`.ini`](../../production/Weidmuller/Transclinic/WebdynSun/OTH_Weidmuller_Transclinic_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Weidmuller_610_Generic.csv`](../../production/Weidmuller/610/WebdynSunPM/MET_Weidmuller_610_Generic.csv) | [2576780000_00_02-2018_MAN_EM_610_EN.pdf](./2576780000_00_02-2018_MAN_EM_610_EN.pdf) |
| [`OTH_Weidmuller_Transclinic_Generic.csv`](../../production/Weidmuller/Transclinic/WebdynSunPM/OTH_Weidmuller_Transclinic_Generic.csv) | [Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf](./Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf) |
