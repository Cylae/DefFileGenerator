# SolaX — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/SolaX/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `SolaX`
- **Sources officielles archivées** : `3`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/SolaX/README_DOC.md`](../../production/SolaX/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-SOL-001` | [614.00663.02-X3-FORTH-User-Manual.pdf](./614.00663.02-X3-FORTH-User-Manual.pdf) | `PDF` | 7190.9 KiB | `84e10c019c72f95f...` | [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) ([`.ini`](../../production/SolaX/FORTH-MEGA/WebdynSun/INV_SolaX_FORTH-MEGA_Generic.ini)) |
| `SRC-SOL-002` | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) | `PDF` | 541.0 KiB | `f5e832fd3c1a31b1...` | [`INV_SolaX_EMS1000-PRO_Generic.csv`](../../production/SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv) ([`.ini`](../../production/SolaX/EMS1000-PRO/WebdynSun/INV_SolaX_EMS1000-PRO_Generic.ini))<br>[`INV_SolaX_MICG2-PROG2_Generic.csv`](../../production/SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) ([`.ini`](../../production/SolaX/MICG2-PROG2/WebdynSun/INV_SolaX_MICG2-PROG2_Generic.ini)) |
| `SRC-SOL-003` | [Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）.pdf](./Solax%20X3-FORTH%20X3-MEGA%20Modbus-RTU%20comms%20protocol%EF%BC%882022.12.15%EF%BC%89.pdf) | `PDF` | 978.1 KiB | `a8e91d435a968490...` | [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) ([`.ini`](../../production/SolaX/FORTH-MEGA/WebdynSun/INV_SolaX_FORTH-MEGA_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_SolaX_EMS1000-PRO_Generic.csv`](../../production/SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv) | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) |
| [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) | [614.00663.02-X3-FORTH-User-Manual.pdf](./614.00663.02-X3-FORTH-User-Manual.pdf) |
| [`INV_SolaX_FORTH-MEGA_Generic.csv`](../../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) | [Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）.pdf](./Solax%20X3-FORTH%20X3-MEGA%20Modbus-RTU%20comms%20protocol%EF%BC%882022.12.15%EF%BC%89.pdf) |
| [`INV_SolaX_MICG2-PROG2_Generic.csv`](../../production/SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](./Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) |
