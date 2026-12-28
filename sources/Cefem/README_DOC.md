# Cefem — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Cefem/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Cefem`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Cefem/README_DOC.md`](../../production/Cefem/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-CEF-001` | [DEF_InverterTrioSun36KVA(FichierFourniParCEFEM).CSV](./DEF_InverterTrioSun36KVA%28FichierFourniParCEFEM%29.CSV) | `primary_spec` | `CSV` | 3.4 KiB | `89783d74720e9f18...` | [`INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv`](../../production/Cefem/DEF_InverterTrioSun36KVA/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv) ([`.ini`](../../production/Cefem/DEF_InverterTrioSun36KVA/WebdynSun/INV_Cefem_DEF_InverterTrioSun36KVA_Generic.ini))<br>[`INV_Cefem_DEF_InverterTrioSun_Generic.csv`](../../production/Cefem/DEF_InverterTrioSun/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun_Generic.csv) ([`.ini`](../../production/Cefem/DEF_InverterTrioSun/WebdynSun/INV_Cefem_DEF_InverterTrioSun_Generic.ini))<br>[`MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv`](../../production/Cefem/DEF_GridMeterChauvinArnouxUlysTT/WebdynSunPM/MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv) ([`.ini`](../../production/Cefem/DEF_GridMeterChauvinArnouxUlysTT/WebdynSun/MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.ini)) |
| `SRC-CEF-002` | [Table Modbus Trio-Sun Trio-Top 2020_07_01.pdf](./Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.pdf) | `primary_spec` | `PDF` | 92.3 KiB | `42129d3f6901acc9...` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) ([`.ini`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSun/INV_Cefem_Modbus_TrioSunTrioTop_Generic.ini)) |
| `SRC-CEF-003` | [Table Modbus Trio-Sun Trio-Top 2020_07_01.xlsx](./Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.xlsx) | `primary_spec` | `XLSX` | 21.3 KiB | `92449487fd155a37...` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) ([`.ini`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSun/INV_Cefem_Modbus_TrioSunTrioTop_Generic.ini)) |
| `SRC-CEF-004` | [Table Modbus Trio-Sun Trio-Top 2022_05_03.pdf](./Table%20Modbus%20Trio-Sun%20Trio-Top%202022_05_03.pdf) | `primary_spec` | `PDF` | 106.5 KiB | `6b49e3db2d8a4a67...` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) ([`.ini`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSun/INV_Cefem_Modbus_TrioSunTrioTop_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv`](../../production/Cefem/DEF_InverterTrioSun36KVA/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv) | [DEF_InverterTrioSun36KVA(FichierFourniParCEFEM).CSV](./DEF_InverterTrioSun36KVA%28FichierFourniParCEFEM%29.CSV) |
| [`INV_Cefem_DEF_InverterTrioSun_Generic.csv`](../../production/Cefem/DEF_InverterTrioSun/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun_Generic.csv) | [DEF_InverterTrioSun36KVA(FichierFourniParCEFEM).CSV](./DEF_InverterTrioSun36KVA%28FichierFourniParCEFEM%29.CSV) |
| [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | [Table Modbus Trio-Sun Trio-Top 2020_07_01.pdf](./Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.pdf) |
| [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | [Table Modbus Trio-Sun Trio-Top 2020_07_01.xlsx](./Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.xlsx) |
| [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | [Table Modbus Trio-Sun Trio-Top 2022_05_03.pdf](./Table%20Modbus%20Trio-Sun%20Trio-Top%202022_05_03.pdf) |
| [`MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv`](../../production/Cefem/DEF_GridMeterChauvinArnouxUlysTT/WebdynSunPM/MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv) | [DEF_InverterTrioSun36KVA(FichierFourniParCEFEM).CSV](./DEF_InverterTrioSun36KVA%28FichierFourniParCEFEM%29.CSV) |
