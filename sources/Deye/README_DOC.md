# Deye — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Deye/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Deye`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Deye/README_DOC.md`](../../production/Deye/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-DEY-001` | [Deye_Modbus_Protocol_V118.pdf](./Deye_Modbus_Protocol_V118.pdf) | `primary_spec` | `PDF` | 1360.2 KiB | `7444d2ef7dee282d...` | [`INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv`](../../production/Deye/SUN_Hybrid_1Ph_V118/WebdynSunPM/INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv) ([`.ini`](../../production/Deye/SUN_Hybrid_1Ph_V118/WebdynSun/INV_Deye_SUN_Hybrid_1Ph_V118_Generic.ini))<br>[`INV_Deye_SUN_Microinverter_V118_Generic.csv`](../../production/Deye/SUN_Microinverter_V118/WebdynSunPM/INV_Deye_SUN_Microinverter_V118_Generic.csv) ([`.ini`](../../production/Deye/SUN_Microinverter_V118/WebdynSun/INV_Deye_SUN_Microinverter_V118_Generic.ini))<br>[`INV_Deye_SUN_String_V118_Generic.csv`](../../production/Deye/SUN_String_V118/WebdynSunPM/INV_Deye_SUN_String_V118_Generic.csv) ([`.ini`](../../production/Deye/SUN_String_V118/WebdynSun/INV_Deye_SUN_String_V118_Generic.ini)) |
| `SRC-DEY-002` | [SUN 30-60K-G03 user manual.pdf](./SUN%2030-60K-G03%20user%20manual.pdf) | `primary_spec` | `PDF` | 3021.5 KiB | `a37a8ec2d8a41bff...` | [`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) ([`.ini`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSun/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.ini)) |
| `SRC-DEY-003` | [Sunspec-PICS-DEYE-SUN-0820.xlsx](./Sunspec-PICS-DEYE-SUN-0820.xlsx) | `sunspec_pics` | `XLSX` | 34.2 KiB | `d72e01f8a1ad5a9b...` | [`INV_Deye_SUN_0820_Controls.csv`](../../production/Deye/SUN_0820_Controls/WebdynSunPM/INV_Deye_SUN_0820_Controls.csv) ([`.ini`](../../production/Deye/SUN_0820_Controls/WebdynSun/INV_Deye_SUN_0820_Controls.ini))<br>[`INV_Deye_SUN_0820_SunSpec.csv`](../../production/Deye/SUN_0820_SunSpec/WebdynSunPM/INV_Deye_SUN_0820_SunSpec.csv) ([`.ini`](../../production/Deye/SUN_0820_SunSpec/WebdynSun/INV_Deye_SUN_0820_SunSpec.ini))<br>[`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) ([`.ini`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSun/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Deye_SUN_0820_Controls.csv`](../../production/Deye/SUN_0820_Controls/WebdynSunPM/INV_Deye_SUN_0820_Controls.csv) | [Sunspec-PICS-DEYE-SUN-0820.xlsx](./Sunspec-PICS-DEYE-SUN-0820.xlsx) |
| [`INV_Deye_SUN_0820_SunSpec.csv`](../../production/Deye/SUN_0820_SunSpec/WebdynSunPM/INV_Deye_SUN_0820_SunSpec.csv) | [Sunspec-PICS-DEYE-SUN-0820.xlsx](./Sunspec-PICS-DEYE-SUN-0820.xlsx) |
| [`INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv`](../../production/Deye/SUN_Hybrid_1Ph_V118/WebdynSunPM/INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv) | [Deye_Modbus_Protocol_V118.pdf](./Deye_Modbus_Protocol_V118.pdf) |
| [`INV_Deye_SUN_Microinverter_V118_Generic.csv`](../../production/Deye/SUN_Microinverter_V118/WebdynSunPM/INV_Deye_SUN_Microinverter_V118_Generic.csv) | [Deye_Modbus_Protocol_V118.pdf](./Deye_Modbus_Protocol_V118.pdf) |
| [`INV_Deye_SUN_String_V118_Generic.csv`](../../production/Deye/SUN_String_V118/WebdynSunPM/INV_Deye_SUN_String_V118_Generic.csv) | [Deye_Modbus_Protocol_V118.pdf](./Deye_Modbus_Protocol_V118.pdf) |
| [`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) | [SUN 30-60K-G03 user manual.pdf](./SUN%2030-60K-G03%20user%20manual.pdf) |
| [`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](../../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) | [Sunspec-PICS-DEYE-SUN-0820.xlsx](./Sunspec-PICS-DEYE-SUN-0820.xlsx) |
