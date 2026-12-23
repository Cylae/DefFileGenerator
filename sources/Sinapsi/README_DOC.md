# Sinapsi — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Sinapsi/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Sinapsi`
- **Sources officielles archivées** : `1`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Sinapsi/README_DOC.md`](../../production/Sinapsi/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-SIN-001` | [MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf](./MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf) | `PDF` | 343.7 KiB | `faf0da906e043412...` | [`COM_Sinapsi_TCP_Modbus_Server_Generic.csv`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSunPM/COM_Sinapsi_TCP_Modbus_Server_Generic.csv) ([`.ini`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSun/COM_Sinapsi_TCP_Modbus_Server_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_Sinapsi_TCP_Modbus_Server_Generic.csv`](../../production/Sinapsi/TCP_Modbus_Server/WebdynSunPM/COM_Sinapsi_TCP_Modbus_Server_Generic.csv) | [MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf](./MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf) |
