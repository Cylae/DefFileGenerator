# Enerfox — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Enerfox/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Enerfox`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Enerfox/README_DOC.md`](../../production/Enerfox/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ENE-001` | [table-modbus-fxm-210-xxx.pdf](./table-modbus-fxm-210-xxx.pdf) | `primary_spec` | `PDF` | 744.3 KiB | `b86faef2660734b0...` | [`MET_Enerfox_FXM-210-XXX_Generic.csv`](../../production/Enerfox/FXM-210-XXX/WebdynSunPM/MET_Enerfox_FXM-210-XXX_Generic.csv) ([`.ini`](../../production/Enerfox/FXM-210-XXX/WebdynSun/MET_Enerfox_FXM-210-XXX_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Enerfox_FXM-210-XXX_Generic.csv`](../../production/Enerfox/FXM-210-XXX/WebdynSunPM/MET_Enerfox_FXM-210-XXX_Generic.csv) | [table-modbus-fxm-210-xxx.pdf](./table-modbus-fxm-210-xxx.pdf) |
