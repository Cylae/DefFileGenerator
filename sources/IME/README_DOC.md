# IME — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/IME/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `IME`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/IME/README_DOC.md`](../../production/IME/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-IME-001` | [NEMO96HD_Protokoll.pdf](./NEMO96HD_Protokoll.pdf) | `primary_spec` | `PDF` | 752.1 KiB | `11e0f08b6221dd90...` | [`MET_IME_Nemo_96HD_Generic.csv`](../../production/IME/Nemo_96HD/WebdynSunPM/MET_IME_Nemo_96HD_Generic.csv) ([`.ini`](../../production/IME/Nemo_96HD/WebdynSun/MET_IME_Nemo_96HD_Generic.ini))<br>[`MET_Imesys_NEMO_96HDLe_Generic.csv`](../../production/Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv) ([`.ini`](../../production/Imesys/NEMO_96HDLe/WebdynSun/MET_Imesys_NEMO_96HDLe_Generic.ini)) |
| `SRC-IME-002` | [PR139FR.pdf](./PR139FR.pdf) | `primary_spec` | `PDF` | 107.7 KiB | `0435382818290ecc...` | [`MET_IME_Nemo_96HDLe_Generic.csv`](../../production/IME/Nemo_96HDLe/WebdynSunPM/MET_IME_Nemo_96HDLe_Generic.csv) ([`.ini`](../../production/IME/Nemo_96HDLe/WebdynSun/MET_IME_Nemo_96HDLe_Generic.ini))<br>[`MET_Imesys_NEMO_96HDLe_Generic.csv`](../../production/Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv) ([`.ini`](../../production/Imesys/NEMO_96HDLe/WebdynSun/MET_Imesys_NEMO_96HDLe_Generic.ini))<br>[`OTH_Imesys_PR139FR_Generic.csv`](../../production/Imesys/PR139FR/WebdynSunPM/OTH_Imesys_PR139FR_Generic.csv) ([`.ini`](../../production/Imesys/PR139FR/WebdynSun/OTH_Imesys_PR139FR_Generic.ini)) |
| `SRC-IME-003` | [PR_CE4DF3DTCL1FR.pdf](./PR_CE4DF3DTCL1FR.pdf) | `primary_spec` | `PDF` | 294.9 KiB | `297f303a604187e6...` | [`MET_IME_CE4DF3DTMID_Generic.csv`](../../production/IME/CE4DF3DTMID/WebdynSunPM/MET_IME_CE4DF3DTMID_Generic.csv) ([`.ini`](../../production/IME/CE4DF3DTMID/WebdynSun/MET_IME_CE4DF3DTMID_Generic.ini))<br>[`MET_IME_CE4TBDTMID_Generic.csv`](../../production/IME/CE4TBDTMID/WebdynSunPM/MET_IME_CE4TBDTMID_Generic.csv) ([`.ini`](../../production/IME/CE4TBDTMID/WebdynSun/MET_IME_CE4TBDTMID_Generic.ini))<br>[`MET_IME_GENERIC_Generic.csv`](../../production/IME/Generic/WebdynSunPM/MET_IME_GENERIC_Generic.csv) ([`.ini`](../../production/IME/Generic/WebdynSun/MET_IME_GENERIC_Generic.ini))<br>[`MET_IME_IM-MFD4ORFCDT1_Generic.csv`](../../production/IME/IM-MFD4ORFCDT1/WebdynSunPM/MET_IME_IM-MFD4ORFCDT1_Generic.csv) ([`.ini`](../../production/IME/IM-MFD4ORFCDT1/WebdynSun/MET_IME_IM-MFD4ORFCDT1_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_IME_CE4DF3DTMID_Generic.csv`](../../production/IME/CE4DF3DTMID/WebdynSunPM/MET_IME_CE4DF3DTMID_Generic.csv) | [PR_CE4DF3DTCL1FR.pdf](./PR_CE4DF3DTCL1FR.pdf) |
| [`MET_IME_CE4TBDTMID_Generic.csv`](../../production/IME/CE4TBDTMID/WebdynSunPM/MET_IME_CE4TBDTMID_Generic.csv) | [PR_CE4DF3DTCL1FR.pdf](./PR_CE4DF3DTCL1FR.pdf) |
| [`MET_IME_GENERIC_Generic.csv`](../../production/IME/Generic/WebdynSunPM/MET_IME_GENERIC_Generic.csv) | [PR_CE4DF3DTCL1FR.pdf](./PR_CE4DF3DTCL1FR.pdf) |
| [`MET_IME_IM-MFD4ORFCDT1_Generic.csv`](../../production/IME/IM-MFD4ORFCDT1/WebdynSunPM/MET_IME_IM-MFD4ORFCDT1_Generic.csv) | [PR_CE4DF3DTCL1FR.pdf](./PR_CE4DF3DTCL1FR.pdf) |
| [`MET_IME_Nemo_96HDLe_Generic.csv`](../../production/IME/Nemo_96HDLe/WebdynSunPM/MET_IME_Nemo_96HDLe_Generic.csv) | [PR139FR.pdf](./PR139FR.pdf) |
| [`MET_IME_Nemo_96HD_Generic.csv`](../../production/IME/Nemo_96HD/WebdynSunPM/MET_IME_Nemo_96HD_Generic.csv) | [NEMO96HD_Protokoll.pdf](./NEMO96HD_Protokoll.pdf) |
| [`MET_Imesys_NEMO_96HDLe_Generic.csv`](../../production/Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv) | [NEMO96HD_Protokoll.pdf](./NEMO96HD_Protokoll.pdf) |
| [`MET_Imesys_NEMO_96HDLe_Generic.csv`](../../production/Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv) | [PR139FR.pdf](./PR139FR.pdf) |
| [`OTH_Imesys_PR139FR_Generic.csv`](../../production/Imesys/PR139FR/WebdynSunPM/OTH_Imesys_PR139FR_Generic.csv) | [PR139FR.pdf](./PR139FR.pdf) |
