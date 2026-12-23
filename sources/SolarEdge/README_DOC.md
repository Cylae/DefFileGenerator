# SolarEdge — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/SolarEdge/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `SolarEdge`
- **Sources officielles archivées** : `3` (`2` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : SunSpec Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 115200 bps / TCP 502 / 1502 | 8 data bits, None parity, 1 stop bit | 0-based (SunSpec base 40000..) | Word Order: Big-Endian / SunSpec standard
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/SolarEdge/README_DOC.md`](../../production/SolarEdge/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SOL-005` | [Power Control Open Protocol for SolarEdge Inverters.pdf](./Power%20Control%20Open%20Protocol%20for%20SolarEdge%20Inverters.pdf) | `primary_spec` | `PDF` | 1151.1 KiB | `ef2bbde6b899f2e2...` | [`INV_SolarEdge_ActivePowerControl_Generic.csv`](../../production/SolarEdge/ActivePowerControl/WebdynSunPM/INV_SolarEdge_ActivePowerControl_Generic.csv) ([`.ini`](../../production/SolarEdge/ActivePowerControl/WebdynSun/INV_SolarEdge_ActivePowerControl_Generic.ini))<br>[`INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv`](../../production/SolarEdge/EnhancedPowerControlBlock/WebdynSunPM/INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv) ([`.ini`](../../production/SolarEdge/EnhancedPowerControlBlock/WebdynSun/INV_SolarEdge_EnhancedPowerControlBlock_Generic.ini))<br>[`INV_SolarEdge_EnhancedPowerControl_Generic.csv`](../../production/SolarEdge/EnhancedPowerControl/WebdynSunPM/INV_SolarEdge_EnhancedPowerControl_Generic.csv) ([`.ini`](../../production/SolarEdge/EnhancedPowerControl/WebdynSun/INV_SolarEdge_EnhancedPowerControl_Generic.ini)) |
| `SRC-SOL-007` | [SolarEdge_Sunspec-Implementation-Technical-Note.pdf](./SolarEdge_Sunspec-Implementation-Technical-Note.pdf) | `sunspec_pics` | `PDF` | 1557.5 KiB | `98b79c7b4025c512...` | [`INV_SolarEdge_SE33.3K_SunSpec_Generic.csv`](../../production/SolarEdge/SE33.3K_SunSpec/WebdynSunPM/INV_SolarEdge_SE33.3K_SunSpec_Generic.csv) ([`.ini`](../../production/SolarEdge/SE33.3K_SunSpec/WebdynSun/INV_SolarEdge_SE33.3K_SunSpec_Generic.ini))<br>[`INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv`](../../production/SolarEdge/STEPGUIDEL_SunSpec/WebdynSunPM/INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv) ([`.ini`](../../production/SolarEdge/STEPGUIDEL_SunSpec/WebdynSun/INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_SolarEdge_ActivePowerControl_Generic.csv`](../../production/SolarEdge/ActivePowerControl/WebdynSunPM/INV_SolarEdge_ActivePowerControl_Generic.csv) | [Power Control Open Protocol for SolarEdge Inverters.pdf](./Power%20Control%20Open%20Protocol%20for%20SolarEdge%20Inverters.pdf) |
| [`INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv`](../../production/SolarEdge/EnhancedPowerControlBlock/WebdynSunPM/INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv) | [Power Control Open Protocol for SolarEdge Inverters.pdf](./Power%20Control%20Open%20Protocol%20for%20SolarEdge%20Inverters.pdf) |
| [`INV_SolarEdge_EnhancedPowerControl_Generic.csv`](../../production/SolarEdge/EnhancedPowerControl/WebdynSunPM/INV_SolarEdge_EnhancedPowerControl_Generic.csv) | [Power Control Open Protocol for SolarEdge Inverters.pdf](./Power%20Control%20Open%20Protocol%20for%20SolarEdge%20Inverters.pdf) |
| [`INV_SolarEdge_SE33.3K_SunSpec_Generic.csv`](../../production/SolarEdge/SE33.3K_SunSpec/WebdynSunPM/INV_SolarEdge_SE33.3K_SunSpec_Generic.csv) | [SolarEdge_Sunspec-Implementation-Technical-Note.pdf](./SolarEdge_Sunspec-Implementation-Technical-Note.pdf) |
| [`INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv`](../../production/SolarEdge/STEPGUIDEL_SunSpec/WebdynSunPM/INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv) | [SolarEdge_Sunspec-Implementation-Technical-Note.pdf](./SolarEdge_Sunspec-Implementation-Technical-Note.pdf) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-SOL-006` | [SolarEdge WND Modbus Meter_DS.pdf](./SolarEdge%20WND%20Modbus%20Meter_DS.pdf) | `datasheet_reference` | `PDF` | 530.0 KiB | `40dadd87248449d7...` |
