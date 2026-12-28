# PDL — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/PDL/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `PDL`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/PDL/README_DOC.md`](../../production/PDL/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-PDL-001` | [Elite_440_Modbus_Mapping.xlsx](./Elite_440_Modbus_Mapping.xlsx) | `primary_spec` | `XLSX` | 95.8 KiB | `ed3b14d783a9b631...` | [`MET_PDL_Elite440_Generic.csv`](../../production/PDL/Elite440/WebdynSunPM/MET_PDL_Elite440_Generic.csv) ([`.ini`](../../production/PDL/Elite440/WebdynSun/MET_PDL_Elite440_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_PDL_Elite440_Generic.csv`](../../production/PDL/Elite440/WebdynSunPM/MET_PDL_Elite440_Generic.csv) | [Elite_440_Modbus_Mapping.xlsx](./Elite_440_Modbus_Mapping.xlsx) |
