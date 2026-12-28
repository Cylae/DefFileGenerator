# MCI — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/MCI/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `MCI`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/MCI/README_DOC.md`](../../production/MCI/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-MCI-001` | [RI-D140-C-COMM-V01.pdf](./RI-D140-C-COMM-V01.pdf) | `primary_spec` | `PDF` | 533.8 KiB | `6323746c9db45a6f...` | [`MET_MCI_RI-D140-C_Generic.csv`](../../production/MCI/RI-D140-C/WebdynSunPM/MET_MCI_RI-D140-C_Generic.csv) ([`.ini`](../../production/MCI/RI-D140-C/WebdynSun/MET_MCI_RI-D140-C_Generic.ini)) |
| `SRC-MCI-002` | [ins-CONTAX-D-6041-BUS.pdf](./ins-CONTAX-D-6041-BUS.pdf) | `primary_spec` | `PDF` | 340.9 KiB | `8215319a6a27fece...` | [`OTH_MCI_contax_d_Generic.csv`](../../production/MCI/contax_d/WebdynSunPM/OTH_MCI_contax_d_Generic.csv) ([`.ini`](../../production/MCI/contax_d/WebdynSun/OTH_MCI_contax_d_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_MCI_RI-D140-C_Generic.csv`](../../production/MCI/RI-D140-C/WebdynSunPM/MET_MCI_RI-D140-C_Generic.csv) | [RI-D140-C-COMM-V01.pdf](./RI-D140-C-COMM-V01.pdf) |
| [`OTH_MCI_contax_d_Generic.csv`](../../production/MCI/contax_d/WebdynSunPM/OTH_MCI_contax_d_Generic.csv) | [ins-CONTAX-D-6041-BUS.pdf](./ins-CONTAX-D-6041-BUS.pdf) |
