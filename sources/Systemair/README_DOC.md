# Systemair — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Systemair/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Systemair`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Systemair/README_DOC.md`](../../production/Systemair/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SYS-001` | [Systemair_SAVECair_Modbus_Variable_List.pdf](./Systemair_SAVECair_Modbus_Variable_List.pdf) | `primary_spec` | `PDF` | 166.6 KiB | `c845c0f67d462315...` | [`OTH_Systemair_SAVECair_Ventilation_Generic.csv`](../../production/Systemair/SAVECair_Ventilation/WebdynSunPM/OTH_Systemair_SAVECair_Ventilation_Generic.csv) ([`.ini`](../../production/Systemair/SAVECair_Ventilation/WebdynSun/OTH_Systemair_SAVECair_Ventilation_Generic.ini)) |
| `SRC-SYS-002` | [Systemair_SAVE_Modbus_Variable_List.pdf](./Systemair_SAVE_Modbus_Variable_List.pdf) | `primary_spec` | `PDF` | 1225.7 KiB | `c51d15c1c2dd58ac...` | [`OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv`](../../production/Systemair/SAVE_Classic_Ventilation/WebdynSunPM/OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv) ([`.ini`](../../production/Systemair/SAVE_Classic_Ventilation/WebdynSun/OTH_Systemair_SAVE_Classic_Ventilation_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_Systemair_SAVECair_Ventilation_Generic.csv`](../../production/Systemair/SAVECair_Ventilation/WebdynSunPM/OTH_Systemair_SAVECair_Ventilation_Generic.csv) | [Systemair_SAVECair_Modbus_Variable_List.pdf](./Systemair_SAVECair_Modbus_Variable_List.pdf) |
| [`OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv`](../../production/Systemair/SAVE_Classic_Ventilation/WebdynSunPM/OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv) | [Systemair_SAVE_Modbus_Variable_List.pdf](./Systemair_SAVE_Modbus_Variable_List.pdf) |
