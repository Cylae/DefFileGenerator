# Siemens — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Siemens/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Siemens`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Siemens/README_DOC.md`](../../production/Siemens/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SIE-002` | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.pdf](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.pdf) | `primary_spec` | `PDF` | 594.4 KiB | `ac4eb86300da92f8...` | [`INV_Siemens_GAMESA_Proteus_Generic.csv`](../../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) ([`.ini`](../../production/Siemens/GAMESA_Proteus/WebdynSun/INV_Siemens_GAMESA_Proteus_Generic.ini))<br>[`OTH_Siemens_GD458914_R6_Generic.csv`](../../production/Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) ([`.ini`](../../production/Siemens/GD458914_R6/WebdynSun/OTH_Siemens_GD458914_R6_Generic.ini)) |
| `SRC-SIE-003` | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.xlsx](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.xlsx) | `primary_spec` | `XLSX` | 95.5 KiB | `fcbc35fbb2928e4f...` | [`INV_Siemens_GAMESA_Proteus_Generic.csv`](../../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) ([`.ini`](../../production/Siemens/GAMESA_Proteus/WebdynSun/INV_Siemens_GAMESA_Proteus_Generic.ini))<br>[`OTH_Siemens_GD458914_R6_Generic.csv`](../../production/Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) ([`.ini`](../../production/Siemens/GD458914_R6/WebdynSun/OTH_Siemens_GD458914_R6_Generic.ini)) |
| `SRC-SIE-004` | [Manual Monichek_EN.pdf](./Manual%20Monichek_EN.pdf) | `primary_spec` | `PDF` | 5389.9 KiB | `44d50356188fede4...` | [`OTH_Siemens_DCMonitor_Monichek_Generic.csv`](../../production/Siemens/DCMonitor_Monichek/WebdynSunPM/OTH_Siemens_DCMonitor_Monichek_Generic.csv) ([`.ini`](../../production/Siemens/DCMonitor_Monichek/WebdynSun/OTH_Siemens_DCMonitor_Monichek_Generic.ini)) |
| `SRC-SIE-005` | [Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf](./Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf) | `primary_spec` | `PDF` | 9093.8 KiB | `32191cd4394b525d...` | [`MET_Siemens_SENTRON_PAC4200_Generic.csv`](../../production/Siemens/SENTRON_PAC4200/WebdynSunPM/MET_Siemens_SENTRON_PAC4200_Generic.csv) ([`.ini`](../../production/Siemens/SENTRON_PAC4200/WebdynSun/MET_Siemens_SENTRON_PAC4200_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Siemens_GAMESA_Proteus_Generic.csv`](../../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.pdf](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.pdf) |
| [`INV_Siemens_GAMESA_Proteus_Generic.csv`](../../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.xlsx](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.xlsx) |
| [`MET_Siemens_SENTRON_PAC4200_Generic.csv`](../../production/Siemens/SENTRON_PAC4200/WebdynSunPM/MET_Siemens_SENTRON_PAC4200_Generic.csv) | [Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf](./Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf) |
| [`OTH_Siemens_DCMonitor_Monichek_Generic.csv`](../../production/Siemens/DCMonitor_Monichek/WebdynSunPM/OTH_Siemens_DCMonitor_Monichek_Generic.csv) | [Manual Monichek_EN.pdf](./Manual%20Monichek_EN.pdf) |
| [`OTH_Siemens_GD458914_R6_Generic.csv`](../../production/Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.pdf](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.pdf) |
| [`OTH_Siemens_GD458914_R6_Generic.csv`](../../production/Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.xlsx](./GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.xlsx) |
