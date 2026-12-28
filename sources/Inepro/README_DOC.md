# Inepro — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Inepro/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Inepro`
- **Sources officielles archivées** : `3` (`2` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Inepro/README_DOC.md`](../../production/Inepro/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-INE-001` | [Modbus register map - Inepro PRO1MOD_PRO380MOD.pdf](./Modbus%20register%20map%20-%20Inepro%20PRO1MOD_PRO380MOD.pdf) | `primary_spec` | `PDF` | 3300.8 KiB | `d3199a3178ba9beb...` | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](../../production/Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv) ([`.ini`](../../production/Inepro/PRO380-MOD-CT/WebdynSun/MET_Inepro_PRO380-MOD-CT_Generic.ini))<br>[`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv) ([`.ini`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSun/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.ini)) |
| `SRC-INE-002` | [PRO380-Modbus table.pdf](./PRO380-Modbus%20table.pdf) | `primary_spec` | `PDF` | 130.9 KiB | `c3a9af2e54468063...` | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](../../production/Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv) ([`.ini`](../../production/Inepro/PRO380-MOD-CT/WebdynSun/MET_Inepro_PRO380-MOD-CT_Generic.ini))<br>[`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv) ([`.ini`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSun/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.ini))<br>[`MET_SolarLog_POLIER_PROMOD380_Generic.csv`](../../production/SolarLog/POLIER_PROMOD380/WebdynSunPM/MET_SolarLog_POLIER_PROMOD380_Generic.csv) ([`.ini`](../../production/SolarLog/POLIER_PROMOD380/WebdynSun/MET_SolarLog_POLIER_PROMOD380_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](../../production/Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv) | [Modbus register map - Inepro PRO1MOD_PRO380MOD.pdf](./Modbus%20register%20map%20-%20Inepro%20PRO1MOD_PRO380MOD.pdf) |
| [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](../../production/Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv) | [PRO380-Modbus table.pdf](./PRO380-Modbus%20table.pdf) |
| [`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv) | [Modbus register map - Inepro PRO1MOD_PRO380MOD.pdf](./Modbus%20register%20map%20-%20Inepro%20PRO1MOD_PRO380MOD.pdf) |
| [`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](../../production/Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv) | [PRO380-Modbus table.pdf](./PRO380-Modbus%20table.pdf) |
| [`MET_SolarLog_POLIER_PROMOD380_Generic.csv`](../../production/SolarLog/POLIER_PROMOD380/WebdynSunPM/MET_SolarLog_POLIER_PROMOD380_Generic.csv) | [PRO380-Modbus table.pdf](./PRO380-Modbus%20table.pdf) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-INE-003` | [PRO380-user-manual-V2 18v6.pdf](./PRO380-user-manual-V2%2018v6.pdf) | `datasheet_reference` | `PDF` | 5268.4 KiB | `32a391b92bc34a87...` |
