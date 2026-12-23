# PQPlus — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/PQPlus/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `PQPlus`
- **Sources officielles archivées** : `2`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/PQPlus/README_DOC.md`](../../production/PQPlus/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-PQP-001` | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](./14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) | `CSV` | 6.9 KiB | `e20ce8c459407b27...` | [`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) ([`.ini`](../../production/PQPlus/UMD96/WebdynSun/MET_PQPlus_UMD96_Generic.ini)) |
| `SRC-PQP-002` | [pqplus-com-protokoll-modbus_3_0.pdf](./pqplus-com-protokoll-modbus_3_0.pdf) | `PDF` | 2340.2 KiB | `766db730562de093...` | *Référence constructeur* |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_PQPlus_UMD96_Generic.csv`](../../production/PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](./14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) |
