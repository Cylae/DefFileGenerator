# Vaisala — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Vaisala/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Vaisala`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Vaisala/README_DOC.md`](../../production/Vaisala/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-VAI-001` | [Vaisala_WXT530_Modbus_M212248EN.pdf](./Vaisala_WXT530_Modbus_M212248EN.pdf) | `primary_spec` | `PDF` | 385.5 KiB | `c10108fd51cc9cdf...` | [`SEN_Vaisala_WXT530_Generic.csv`](../../production/Vaisala/WXT530/WebdynSunPM/SEN_Vaisala_WXT530_Generic.csv) ([`.ini`](../../production/Vaisala/WXT530/WebdynSun/SEN_Vaisala_WXT530_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_Vaisala_WXT530_Generic.csv`](../../production/Vaisala/WXT530/WebdynSunPM/SEN_Vaisala_WXT530_Generic.csv) | [Vaisala_WXT530_Modbus_M212248EN.pdf](./Vaisala_WXT530_Modbus_M212248EN.pdf) |
