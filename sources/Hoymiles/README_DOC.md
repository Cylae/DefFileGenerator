# Hoymiles — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Hoymiles/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Hoymiles`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Hoymiles/README_DOC.md`](../../production/Hoymiles/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-HOY-001` | [Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf](./Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf) | `primary_spec` | `PDF` | 2023.2 KiB | `cfa8a751dcb878b9...` | [`COM_Hoymiles_GENERIC_Generic.csv`](../../production/Hoymiles/GENERIC/WebdynSunPM/COM_Hoymiles_GENERIC_Generic.csv) ([`.ini`](../../production/Hoymiles/GENERIC/WebdynSun/COM_Hoymiles_GENERIC_Generic.ini))<br>[`INV_Hoymiles_MICRO_Generic.csv`](../../production/Hoymiles/MICRO/WebdynSunPM/INV_Hoymiles_MICRO_Generic.csv) ([`.ini`](../../production/Hoymiles/MICRO/WebdynSun/INV_Hoymiles_MICRO_Generic.ini))<br>[`MET_Hoymiles_METER_Generic.csv`](../../production/Hoymiles/METER/WebdynSunPM/MET_Hoymiles_METER_Generic.csv) ([`.ini`](../../production/Hoymiles/METER/WebdynSun/MET_Hoymiles_METER_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_Hoymiles_GENERIC_Generic.csv`](../../production/Hoymiles/GENERIC/WebdynSunPM/COM_Hoymiles_GENERIC_Generic.csv) | [Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf](./Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf) |
| [`INV_Hoymiles_MICRO_Generic.csv`](../../production/Hoymiles/MICRO/WebdynSunPM/INV_Hoymiles_MICRO_Generic.csv) | [Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf](./Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf) |
| [`MET_Hoymiles_METER_Generic.csv`](../../production/Hoymiles/METER/WebdynSunPM/MET_Hoymiles_METER_Generic.csv) | [Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf](./Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf) |
