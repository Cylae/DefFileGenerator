# Circutor — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Circutor/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Circutor`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Circutor/README_DOC.md`](../../production/Circutor/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-CIR-001` | [Circutor_CEM_C31_Manual.pdf](./Circutor_CEM_C31_Manual.pdf) | `primary_spec` | `PDF` | 10814.9 KiB | `9277cb72737d553c...` | [`MET_Circutor_CEM_C31_Generic.csv`](../../production/Circutor/CEM_C31/WebdynSunPM/MET_Circutor_CEM_C31_Generic.csv) ([`.ini`](../../production/Circutor/CEM_C31/WebdynSun/MET_Circutor_CEM_C31_Generic.ini)) |
| `SRC-CIR-002` | [Circutor_CVM_C10_Manual.pdf](./Circutor_CVM_C10_Manual.pdf) | `primary_spec` | `PDF` | 7150.1 KiB | `b250148172b72495...` | [`MET_Circutor_CVME3MINI_Generic.csv`](../../production/Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) ([`.ini`](../../production/Circutor/CVME3MINI/WebdynSun/MET_Circutor_CVME3MINI_Generic.ini))<br>[`MET_Circutor_CVM_C10_Generic.csv`](../../production/Circutor/CVM_C10/WebdynSunPM/MET_Circutor_CVM_C10_Generic.csv) ([`.ini`](../../production/Circutor/CVM_C10/WebdynSun/MET_Circutor_CVM_C10_Generic.ini)) |
| `SRC-CIR-003` | [Manual_CVM-E3-MINI_V19D_FR.pdf](./Manual_CVM-E3-MINI_V19D_FR.pdf) | `primary_spec` | `PDF` | 1925.6 KiB | `981c05d367e5d00e...` | [`MET_Circutor_CVME3MINI_Generic.csv`](../../production/Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) ([`.ini`](../../production/Circutor/CVME3MINI/WebdynSun/MET_Circutor_CVME3MINI_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Circutor_CEM_C31_Generic.csv`](../../production/Circutor/CEM_C31/WebdynSunPM/MET_Circutor_CEM_C31_Generic.csv) | [Circutor_CEM_C31_Manual.pdf](./Circutor_CEM_C31_Manual.pdf) |
| [`MET_Circutor_CVME3MINI_Generic.csv`](../../production/Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) | [Circutor_CVM_C10_Manual.pdf](./Circutor_CVM_C10_Manual.pdf) |
| [`MET_Circutor_CVME3MINI_Generic.csv`](../../production/Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) | [Manual_CVM-E3-MINI_V19D_FR.pdf](./Manual_CVM-E3-MINI_V19D_FR.pdf) |
| [`MET_Circutor_CVM_C10_Generic.csv`](../../production/Circutor/CVM_C10/WebdynSunPM/MET_Circutor_CVM_C10_Generic.csv) | [Circutor_CVM_C10_Manual.pdf](./Circutor_CVM_C10_Manual.pdf) |
