# EKO — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/EKO/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `EKO`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/EKO/README_DOC.md`](../../production/EKO/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-EKO-001` | [RSB-02_Manual20260430V3.pdf](./RSB-02_Manual20260430V3.pdf) | `primary_spec` | `PDF` | 4175.2 KiB | `56ed69010b0ab534...` | [`SEN_EKO_MS40_Generic.csv`](../../production/EKO/MS40/WebdynSunPM/SEN_EKO_MS40_Generic.csv) ([`.ini`](../../production/EKO/MS40/WebdynSun/SEN_EKO_MS40_Generic.ini))<br>[`SEN_EKO_MS80_Generic.csv`](../../production/EKO/MS80/WebdynSunPM/SEN_EKO_MS80_Generic.csv) ([`.ini`](../../production/EKO/MS80/WebdynSun/SEN_EKO_MS80_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_EKO_MS40_Generic.csv`](../../production/EKO/MS40/WebdynSunPM/SEN_EKO_MS40_Generic.csv) | [RSB-02_Manual20260430V3.pdf](./RSB-02_Manual20260430V3.pdf) |
| [`SEN_EKO_MS80_Generic.csv`](../../production/EKO/MS80/WebdynSunPM/SEN_EKO_MS80_Generic.csv) | [RSB-02_Manual20260430V3.pdf](./RSB-02_Manual20260430V3.pdf) |
