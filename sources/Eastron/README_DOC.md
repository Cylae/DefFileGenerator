# Eastron — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Eastron/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Eastron`
- **Sources officielles archivées** : `5` (`5` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Eastron/README_DOC.md`](../../production/Eastron/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-EAS-001` | [Eastron_SDM120_Modbus_Protocol_V2.4.pdf](./Eastron_SDM120_Modbus_Protocol_V2.4.pdf) | `primary_spec` | `PDF` | 232.8 KiB | `9353b6813b2de3bc...` | [`MET_Eastron_SDM120_Modbus_Generic.csv`](../../production/Eastron/SDM120_Modbus/WebdynSunPM/MET_Eastron_SDM120_Modbus_Generic.csv) ([`.ini`](../../production/Eastron/SDM120_Modbus/WebdynSun/MET_Eastron_SDM120_Modbus_Generic.ini)) |
| `SRC-EAS-002` | [Eastron_SDM230_Modbus_Protocol.pdf](./Eastron_SDM230_Modbus_Protocol.pdf) | `primary_spec` | `PDF` | 330.4 KiB | `054df0b07ea30a3a...` | [`MET_Eastron_SDM230_Modbus_Generic.csv`](../../production/Eastron/SDM230_Modbus/WebdynSunPM/MET_Eastron_SDM230_Modbus_Generic.csv) ([`.ini`](../../production/Eastron/SDM230_Modbus/WebdynSun/MET_Eastron_SDM230_Modbus_Generic.ini)) |
| `SRC-EAS-003` | [Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf](./Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf) | `primary_spec` | `PDF` | 564.2 KiB | `3f48bbb3bd7ffc55...` | [`MET_Eastron_SDM630MCT_Generic.csv`](../../production/Eastron/SDM630MCT/WebdynSunPM/MET_Eastron_SDM630MCT_Generic.csv) ([`.ini`](../../production/Eastron/SDM630MCT/WebdynSun/MET_Eastron_SDM630MCT_Generic.ini)) |
| `SRC-EAS-004` | [Eastron_SDM72D_M_Modbus_Protocol.pdf](./Eastron_SDM72D_M_Modbus_Protocol.pdf) | `primary_spec` | `PDF` | 143.0 KiB | `1b4c18526485422b...` | [`MET_Eastron_SDM72D_M_Generic.csv`](../../production/Eastron/SDM72D_M/WebdynSunPM/MET_Eastron_SDM72D_M_Generic.csv) ([`.ini`](../../production/Eastron/SDM72D_M/WebdynSun/MET_Eastron_SDM72D_M_Generic.ini)) |
| `SRC-EAS-005` | [SDM630-Modbus_Protocol.pdf](./SDM630-Modbus_Protocol.pdf) | `primary_spec` | `PDF` | 457.8 KiB | `3d52dbcc452ffc9f...` | [`MET_Eastron_SDM630_Modbus_V2_Generic.csv`](../../production/Eastron/SDM630_Modbus_V2/WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv) ([`.ini`](../../production/Eastron/SDM630_Modbus_V2/WebdynSun/MET_Eastron_SDM630_Modbus_V2_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Eastron_SDM120_Modbus_Generic.csv`](../../production/Eastron/SDM120_Modbus/WebdynSunPM/MET_Eastron_SDM120_Modbus_Generic.csv) | [Eastron_SDM120_Modbus_Protocol_V2.4.pdf](./Eastron_SDM120_Modbus_Protocol_V2.4.pdf) |
| [`MET_Eastron_SDM230_Modbus_Generic.csv`](../../production/Eastron/SDM230_Modbus/WebdynSunPM/MET_Eastron_SDM230_Modbus_Generic.csv) | [Eastron_SDM230_Modbus_Protocol.pdf](./Eastron_SDM230_Modbus_Protocol.pdf) |
| [`MET_Eastron_SDM630MCT_Generic.csv`](../../production/Eastron/SDM630MCT/WebdynSunPM/MET_Eastron_SDM630MCT_Generic.csv) | [Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf](./Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf) |
| [`MET_Eastron_SDM630_Modbus_V2_Generic.csv`](../../production/Eastron/SDM630_Modbus_V2/WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv) | [SDM630-Modbus_Protocol.pdf](./SDM630-Modbus_Protocol.pdf) |
| [`MET_Eastron_SDM72D_M_Generic.csv`](../../production/Eastron/SDM72D_M/WebdynSunPM/MET_Eastron_SDM72D_M_Generic.csv) | [Eastron_SDM72D_M_Modbus_Protocol.pdf](./Eastron_SDM72D_M_Modbus_Protocol.pdf) |
