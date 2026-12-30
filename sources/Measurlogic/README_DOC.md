# Measurlogic — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Measurlogic/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Measurlogic`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Measurlogic/README_DOC.md`](../../production/Measurlogic/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-MEA-001` | [Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf](./Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) | `sunspec_pics` | `PDF` | 353.9 KiB | `e2473393515369c5...` | [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](../../production/Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv) ([`.ini`](../../production/Measurlogic/DTS_AC_Series/WebdynSun/MET_Measurlogic_DTS_AC_Series_Generic.ini))<br>[`MET_Measurlogic_DTS_DC_Series_Generic.csv`](../../production/Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) ([`.ini`](../../production/Measurlogic/DTS_DC_Series/WebdynSun/MET_Measurlogic_DTS_DC_Series_Generic.ini)) |
| `SRC-MEA-002` | [Measurlogic-DTS-Modbus-Map-R23D-1.pdf](./Measurlogic-DTS-Modbus-Map-R23D-1.pdf) | `primary_spec` | `PDF` | 732.5 KiB | `e6c1b36d09f52ce2...` | [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](../../production/Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv) ([`.ini`](../../production/Measurlogic/DTS_AC_Series/WebdynSun/MET_Measurlogic_DTS_AC_Series_Generic.ini))<br>[`MET_Measurlogic_DTS_DC_Series_Generic.csv`](../../production/Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) ([`.ini`](../../production/Measurlogic/DTS_DC_Series/WebdynSun/MET_Measurlogic_DTS_DC_Series_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](../../production/Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv) | [Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf](./Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) |
| [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](../../production/Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv) | [Measurlogic-DTS-Modbus-Map-R23D-1.pdf](./Measurlogic-DTS-Modbus-Map-R23D-1.pdf) |
| [`MET_Measurlogic_DTS_DC_Series_Generic.csv`](../../production/Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) | [Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf](./Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) |
| [`MET_Measurlogic_DTS_DC_Series_Generic.csv`](../../production/Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) | [Measurlogic-DTS-Modbus-Map-R23D-1.pdf](./Measurlogic-DTS-Modbus-Map-R23D-1.pdf) |
