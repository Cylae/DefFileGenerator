# Smappee — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Smappee/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Smappee`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Smappee/README_DOC.md`](../../production/Smappee/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SMA-021` | [Smappee Infinity Modbus energy meter registers.xlsx](./Smappee%20Infinity%20Modbus%20energy%20meter%20registers.xlsx) | `primary_spec` | `XLSX` | 156.1 KiB | `94ef9fea4ac8461c...` | [`MET_Smappee_Infinity_Generic.csv`](../../production/Smappee/Infinity/WebdynSunPM/MET_Smappee_Infinity_Generic.csv) ([`.ini`](../../production/Smappee/Infinity/WebdynSun/MET_Smappee_Infinity_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Smappee_Infinity_Generic.csv`](../../production/Smappee/Infinity/WebdynSunPM/MET_Smappee_Infinity_Generic.csv) | [Smappee Infinity Modbus energy meter registers.xlsx](./Smappee%20Infinity%20Modbus%20energy%20meter%20registers.xlsx) |
