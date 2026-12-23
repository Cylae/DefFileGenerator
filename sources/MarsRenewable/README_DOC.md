# MarsRenewable — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/MarsRenewable/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `MarsRenewable`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : TCP Port 502 | Modbus TCP encapsulation | 0-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/MarsRenewable/README_DOC.md`](../../production/MarsRenewable/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-MAR-001` | [MarsLocalController_IO List_ModbusTCP_V7.0.xlsx](./MarsLocalController_IO%20List_ModbusTCP_V7.0.xlsx) | `primary_spec` | `XLSX` | 65.6 KiB | `a7604630355335c4...` | [`COM_MarsRenewable_LocalController_EMS_Generic.csv`](../../production/MarsRenewable/LocalController_EMS/WebdynSunPM/COM_MarsRenewable_LocalController_EMS_Generic.csv) ([`.ini`](../../production/MarsRenewable/LocalController_EMS/WebdynSun/COM_MarsRenewable_LocalController_EMS_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_MarsRenewable_LocalController_EMS_Generic.csv`](../../production/MarsRenewable/LocalController_EMS/WebdynSunPM/COM_MarsRenewable_LocalController_EMS_Generic.csv) | [MarsLocalController_IO List_ModbusTCP_V7.0.xlsx](./MarsLocalController_IO%20List_ModbusTCP_V7.0.xlsx) |
