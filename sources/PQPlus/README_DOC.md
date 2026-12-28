# PQPlus — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/PQPlus/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `PQPlus`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/PQPlus/README_DOC.md`](../../production/PQPlus/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-PQP-001` | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](./14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) | `primary_spec` | `CSV` | 6.9 KiB | `e20ce8c459407b27...` | [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](../../production/AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv) ([`.ini`](../../production/AEberle/14178-PM_MODBUS/WebdynSun/MET_AEberle_14178-PM_MODBUS_Generic.ini))<br>[`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) ([`.ini`](../../production/PQPlus/UMD96/WebdynSun/MET_PQPlus_UMD96_Generic.ini)) |
| `SRC-PQP-002` | [pqplus-com-protokoll-modbus_3_0.pdf](./pqplus-com-protokoll-modbus_3_0.pdf) | `primary_spec` | `PDF` | 2340.2 KiB | `766db730562de093...` | [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](../../production/AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv) ([`.ini`](../../production/AEberle/14178-PM_MODBUS/WebdynSun/MET_AEberle_14178-PM_MODBUS_Generic.ini))<br>[`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) ([`.ini`](../../production/PQPlus/UMD96/WebdynSun/MET_PQPlus_UMD96_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](../../production/AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv) | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](./14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) |
| [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](../../production/AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv) | [pqplus-com-protokoll-modbus_3_0.pdf](./pqplus-com-protokoll-modbus_3_0.pdf) |
| [`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](./14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) |
| [`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) | [pqplus-com-protokoll-modbus_3_0.pdf](./pqplus-com-protokoll-modbus_3_0.pdf) |
