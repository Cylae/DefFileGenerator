# Sinapsi — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Sinapsi/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Sinapsi`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Sinapsi/README_DOC.md`](../../production/Sinapsi/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SIN-001` | [MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf](./MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf) | `primary_spec` | `PDF` | 343.7 KiB | `faf0da906e043412...` | [`COM_Sinapsi_TCP_Modbus_Server_Generic.csv`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSunPM/COM_Sinapsi_TCP_Modbus_Server_Generic.csv) ([`.ini`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSun/COM_Sinapsi_TCP_Modbus_Server_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_Sinapsi_TCP_Modbus_Server_Generic.csv`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSunPM/COM_Sinapsi_TCP_Modbus_Server_Generic.csv) | [MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf](./MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf) |
