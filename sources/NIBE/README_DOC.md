# NIBE — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/NIBE/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `NIBE`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/NIBE/README_DOC.md`](../../production/NIBE/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-NIB-001` | [NIBE_Modbus_S_Series_M12676EN.pdf](./NIBE_Modbus_S_Series_M12676EN.pdf) | `primary_spec` | `PDF` | 1138.2 KiB | `132820fb83849019...` | [`COM_NIBE_SMO_S40_Controller_Generic.csv`](../../production/NIBE/SMO_S40_Controller/WebdynSunPM/COM_NIBE_SMO_S40_Controller_Generic.csv) ([`.ini`](../../production/NIBE/SMO_S40_Controller/WebdynSun/COM_NIBE_SMO_S40_Controller_Generic.ini))<br>[`OTH_NIBE_F2040_HeatPump_Generic.csv`](../../production/NIBE/F2040_HeatPump/WebdynSunPM/OTH_NIBE_F2040_HeatPump_Generic.csv) ([`.ini`](../../production/NIBE/F2040_HeatPump/WebdynSun/OTH_NIBE_F2040_HeatPump_Generic.ini))<br>[`OTH_NIBE_S1155_S1255_HeatPump_Generic.csv`](../../production/NIBE/S1155_S1255_HeatPump/WebdynSunPM/OTH_NIBE_S1155_S1255_HeatPump_Generic.csv) ([`.ini`](../../production/NIBE/S1155_S1255_HeatPump/WebdynSun/OTH_NIBE_S1155_S1255_HeatPump_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_NIBE_SMO_S40_Controller_Generic.csv`](../../production/NIBE/SMO_S40_Controller/WebdynSunPM/COM_NIBE_SMO_S40_Controller_Generic.csv) | [NIBE_Modbus_S_Series_M12676EN.pdf](./NIBE_Modbus_S_Series_M12676EN.pdf) |
| [`OTH_NIBE_F2040_HeatPump_Generic.csv`](../../production/NIBE/F2040_HeatPump/WebdynSunPM/OTH_NIBE_F2040_HeatPump_Generic.csv) | [NIBE_Modbus_S_Series_M12676EN.pdf](./NIBE_Modbus_S_Series_M12676EN.pdf) |
| [`OTH_NIBE_S1155_S1255_HeatPump_Generic.csv`](../../production/NIBE/S1155_S1255_HeatPump/WebdynSunPM/OTH_NIBE_S1155_S1255_HeatPump_Generic.csv) | [NIBE_Modbus_S_Series_M12676EN.pdf](./NIBE_Modbus_S_Series_M12676EN.pdf) |
