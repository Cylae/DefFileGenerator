# MeierNT — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/MeierNT/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `MeierNT`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/MeierNT/README_DOC.md`](../../production/MeierNT/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-MEI-001` | [ADL-SR_ModBus-Registers_Customer_EN.pdf](./ADL-SR_ModBus-Registers_Customer_EN.pdf) | `primary_spec` | `PDF` | 138.9 KiB | `ac5d5e2661e73065...` | [`SEN_MeierNT_ADL-SR_Generic.csv`](../../production/MeierNT/ADL-SR/WebdynSunPM/SEN_MeierNT_ADL-SR_Generic.csv) ([`.ini`](../../production/MeierNT/ADL-SR/WebdynSun/SEN_MeierNT_ADL-SR_Generic.ini))<br>[`SEN_MeierNT_MEIER_ADL-SR_Generic.csv`](../../production/MeierNT/MEIER_ADL-SR/WebdynSunPM/SEN_MeierNT_MEIER_ADL-SR_Generic.csv) ([`.ini`](../../production/MeierNT/MEIER_ADL-SR/WebdynSun/SEN_MeierNT_MEIER_ADL-SR_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_MeierNT_ADL-SR_Generic.csv`](../../production/MeierNT/ADL-SR/WebdynSunPM/SEN_MeierNT_ADL-SR_Generic.csv) | [ADL-SR_ModBus-Registers_Customer_EN.pdf](./ADL-SR_ModBus-Registers_Customer_EN.pdf) |
| [`SEN_MeierNT_MEIER_ADL-SR_Generic.csv`](../../production/MeierNT/MEIER_ADL-SR/WebdynSunPM/SEN_MeierNT_MEIER_ADL-SR_Generic.csv) | [ADL-SR_ModBus-Registers_Customer_EN.pdf](./ADL-SR_ModBus-Registers_Customer_EN.pdf) |
