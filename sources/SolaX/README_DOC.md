# SolaX — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/SolaX/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `SolaX`
- **Sources officielles archivées** : `4` (`3` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/SolaX/README_DOC.md`](../../production/SolaX/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SOL-002` | [SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf](./SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf) | `primary_spec` | `PDF` | 3978.3 KiB | `f5f778d3e1c05569...` | [`INV_SolaX_X1-X3_Generic.csv`](../../production/SolaX/X1-X3/WebdynSunPM/INV_SolaX_X1-X3_Generic.csv) ([`.ini`](../../production/SolaX/X1-X3/WebdynSun/INV_SolaX_X1-X3_Generic.ini))<br>[`INV_SolaX_X1_Hybrid_G4_Generic.csv`](../../production/SolaX/X1_Hybrid_G4/WebdynSunPM/INV_SolaX_X1_Hybrid_G4_Generic.csv) ([`.ini`](../../production/SolaX/X1_Hybrid_G4/WebdynSun/INV_SolaX_X1_Hybrid_G4_Generic.ini))<br>[`INV_SolaX_X3_Hybrid_G4_Generic.csv`](../../production/SolaX/X3_Hybrid_G4/WebdynSunPM/INV_SolaX_X3_Hybrid_G4_Generic.csv) ([`.ini`](../../production/SolaX/X3_Hybrid_G4/WebdynSun/INV_SolaX_X3_Hybrid_G4_Generic.ini)) |
| `SRC-SOL-003` | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) | `primary_spec` | `PDF` | 541.0 KiB | `f5e832fd3c1a31b1...` | [`INV_SolaX_EMS1000-PRO_Generic.csv`](../../production/SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv) ([`.ini`](../../production/SolaX/EMS1000-PRO/WebdynSun/INV_SolaX_EMS1000-PRO_Generic.ini))<br>[`INV_SolaX_MICG2-PROG2_Generic.csv`](../../production/SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) ([`.ini`](../../production/SolaX/MICG2-PROG2/WebdynSun/INV_SolaX_MICG2-PROG2_Generic.ini)) |
| `SRC-SOL-004` | [Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）.pdf](./Solax%20X3-FORTH%20X3-MEGA%20Modbus-RTU%20comms%20protocol%EF%BC%882022.12.15%EF%BC%89.pdf) | `primary_spec` | `PDF` | 978.1 KiB | `a8e91d435a968490...` | [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) ([`.ini`](../../production/SolaX/FORTH-MEGA/WebdynSun/INV_SolaX_FORTH-MEGA_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_SolaX_EMS1000-PRO_Generic.csv`](../../production/SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv) | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) |
| [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) | [Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）.pdf](./Solax%20X3-FORTH%20X3-MEGA%20Modbus-RTU%20comms%20protocol%EF%BC%882022.12.15%EF%BC%89.pdf) |
| [`INV_SolaX_MICG2-PROG2_Generic.csv`](../../production/SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) |
| [`INV_SolaX_X1-X3_Generic.csv`](../../production/SolaX/X1-X3/WebdynSunPM/INV_SolaX_X1-X3_Generic.csv) | [SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf](./SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf) |
| [`INV_SolaX_X1_Hybrid_G4_Generic.csv`](../../production/SolaX/X1_Hybrid_G4/WebdynSunPM/INV_SolaX_X1_Hybrid_G4_Generic.csv) | [SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf](./SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf) |
| [`INV_SolaX_X3_Hybrid_G4_Generic.csv`](../../production/SolaX/X3_Hybrid_G4/WebdynSunPM/INV_SolaX_X3_Hybrid_G4_Generic.csv) | [SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf](./SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-SOL-001` | [614.00663.02-X3-FORTH-User-Manual.pdf](./614.00663.02-X3-FORTH-User-Manual.pdf) | `datasheet_reference` | `PDF` | 7190.9 KiB | `84e10c019c72f95f...` |
