# Bender — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Bender/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Bender`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Bender/README_DOC.md`](../../production/Bender/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-BEN-001` | [Bender_iso685_Modbus_TCP_EN.pdf](./Bender_iso685_Modbus_TCP_EN.pdf) | `primary_spec` | `PDF` | 664.4 KiB | `b9c17a27c369dcc4...` | [`MET_Bender_iso685_Generic.csv`](../../production/Bender/iso685/WebdynSunPM/MET_Bender_iso685_Generic.csv) ([`.ini`](../../production/Bender/iso685/WebdynSun/MET_Bender_iso685_Generic.ini)) |
| `SRC-BEN-002` | [isoPV1685RTU_D00007_A_XXEN.pdf](./isoPV1685RTU_D00007_A_XXEN.pdf) | `primary_spec` | `PDF` | 250.2 KiB | `37cadf3d1ccc1d05...` | [`MET_Bender_ISO_Generic.csv`](../../production/Bender/ISO/WebdynSunPM/MET_Bender_ISO_Generic.csv) ([`.ini`](../../production/Bender/ISO/WebdynSun/MET_Bender_ISO_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Bender_ISO_Generic.csv`](../../production/Bender/ISO/WebdynSunPM/MET_Bender_ISO_Generic.csv) | [isoPV1685RTU_D00007_A_XXEN.pdf](./isoPV1685RTU_D00007_A_XXEN.pdf) |
| [`MET_Bender_iso685_Generic.csv`](../../production/Bender/iso685/WebdynSunPM/MET_Bender_iso685_Generic.csv) | [Bender_iso685_Modbus_TCP_EN.pdf](./Bender_iso685_Modbus_TCP_EN.pdf) |
