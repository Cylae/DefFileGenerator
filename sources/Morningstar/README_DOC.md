# Morningstar — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Morningstar/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Morningstar`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Morningstar/README_DOC.md`](../../production/Morningstar/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-MOR-001` | [Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf](./Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf) | `primary_spec` | `PDF` | 275.3 KiB | `5fa76468db542653...` | [`OTH_Morningstar_SunSaver_MPPT_Generic.csv`](../../production/Morningstar/SunSaver_MPPT/WebdynSunPM/OTH_Morningstar_SunSaver_MPPT_Generic.csv) ([`.ini`](../../production/Morningstar/SunSaver_MPPT/WebdynSun/OTH_Morningstar_SunSaver_MPPT_Generic.ini)) |
| `SRC-MOR-002` | [TriStar_MPPT_Modbus_Specification.pdf](./TriStar_MPPT_Modbus_Specification.pdf) | `primary_spec` | `PDF` | 253.0 KiB | `175cffda01cb2159...` | [`OTH_Morningstar_TriStar_MPPT_Generic.csv`](../../production/Morningstar/TriStar_MPPT/WebdynSunPM/OTH_Morningstar_TriStar_MPPT_Generic.csv) ([`.ini`](../../production/Morningstar/TriStar_MPPT/WebdynSun/OTH_Morningstar_TriStar_MPPT_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_Morningstar_SunSaver_MPPT_Generic.csv`](../../production/Morningstar/SunSaver_MPPT/WebdynSunPM/OTH_Morningstar_SunSaver_MPPT_Generic.csv) | [Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf](./Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf) |
| [`OTH_Morningstar_TriStar_MPPT_Generic.csv`](../../production/Morningstar/TriStar_MPPT/WebdynSunPM/OTH_Morningstar_TriStar_MPPT_Generic.csv) | [TriStar_MPPT_Modbus_Specification.pdf](./TriStar_MPPT_Modbus_Specification.pdf) |
