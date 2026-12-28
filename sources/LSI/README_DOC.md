# LSI — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/LSI/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `LSI`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/LSI/README_DOC.md`](../../production/LSI/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-LSI-001` | [INSTUM_01242_en.pdf](./INSTUM_01242_en.pdf) | `primary_spec` | `PDF` | 1436.0 KiB | `2aa524617749eebc...` | [`SEN_LSI_DPA870_873_Generic.csv`](../../production/LSI/DPA870_873/WebdynSunPM/SEN_LSI_DPA870_873_Generic.csv) ([`.ini`](../../production/LSI/DPA870_873/WebdynSun/SEN_LSI_DPA870_873_Generic.ini))<br>[`SEN_LSI_SRL_LSILASTEM_Generic.csv`](../../production/LSI/SRL_LSILASTEM/WebdynSunPM/SEN_LSI_SRL_LSILASTEM_Generic.csv) ([`.ini`](../../production/LSI/SRL_LSILASTEM/WebdynSun/SEN_LSI_SRL_LSILASTEM_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_LSI_DPA870_873_Generic.csv`](../../production/LSI/DPA870_873/WebdynSunPM/SEN_LSI_DPA870_873_Generic.csv) | [INSTUM_01242_en.pdf](./INSTUM_01242_en.pdf) |
| [`SEN_LSI_SRL_LSILASTEM_Generic.csv`](../../production/LSI/SRL_LSILASTEM/WebdynSunPM/SEN_LSI_SRL_LSILASTEM_Generic.csv) | [INSTUM_01242_en.pdf](./INSTUM_01242_en.pdf) |
