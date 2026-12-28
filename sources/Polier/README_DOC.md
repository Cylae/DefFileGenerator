# Polier — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Polier/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Polier`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Polier/README_DOC.md`](../../production/Polier/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-POL-001` | [mtr5lmod-compteur-electrique-polier.pdf](./mtr5lmod-compteur-electrique-polier.pdf) | `primary_spec` | `PDF` | 272.1 KiB | `aa546ee4cafbf230...` | [`MET_Polier_MTR5LMOD_Generic.csv`](../../production/Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) ([`.ini`](../../production/Polier/MTR5LMOD/WebdynSun/MET_Polier_MTR5LMOD_Generic.ini)) |
| `SRC-POL-002` | [mtr5lmod-table-modbus-1.xlsx](./mtr5lmod-table-modbus-1.xlsx) | `primary_spec` | `XLSX` | 53.2 KiB | `6f914d15652b9314...` | [`MET_Polier_MTR5LMOD_Generic.csv`](../../production/Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) ([`.ini`](../../production/Polier/MTR5LMOD/WebdynSun/MET_Polier_MTR5LMOD_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Polier_MTR5LMOD_Generic.csv`](../../production/Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) | [mtr5lmod-compteur-electrique-polier.pdf](./mtr5lmod-compteur-electrique-polier.pdf) |
| [`MET_Polier_MTR5LMOD_Generic.csv`](../../production/Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) | [mtr5lmod-table-modbus-1.xlsx](./mtr5lmod-table-modbus-1.xlsx) |
