# CyberPower — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/CyberPower/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `CyberPower`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit | 0-based (Holding Registers 40001..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/CyberPower/README_DOC.md`](../../production/CyberPower/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-CYB-001` | [CyberPower Grid_tied PV Inverter Modbus Protocol(V0104) 1.pdf](./CyberPower%20Grid_tied%20PV%20Inverter%20Modbus%20Protocol%28V0104%29%201.pdf) | `primary_spec` | `PDF` | 1565.4 KiB | `53a807570b4bb742...` | [`INV_CyberPower_50000ETL_Generic.csv`](../../production/CyberPower/50000ETL/WebdynSunPM/INV_CyberPower_50000ETL_Generic.csv) ([`.ini`](../../production/CyberPower/50000ETL/WebdynSun/INV_CyberPower_50000ETL_Generic.ini))<br>[`OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv`](../../production/CyberPower/Cyberpower3Ph_50000ETL/WebdynSunPM/OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv) ([`.ini`](../../production/CyberPower/Cyberpower3Ph_50000ETL/WebdynSun/OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_CyberPower_50000ETL_Generic.csv`](../../production/CyberPower/50000ETL/WebdynSunPM/INV_CyberPower_50000ETL_Generic.csv) | [CyberPower Grid_tied PV Inverter Modbus Protocol(V0104) 1.pdf](./CyberPower%20Grid_tied%20PV%20Inverter%20Modbus%20Protocol%28V0104%29%201.pdf) |
| [`OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv`](../../production/CyberPower/Cyberpower3Ph_50000ETL/WebdynSunPM/OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv) | [CyberPower Grid_tied PV Inverter Modbus Protocol(V0104) 1.pdf](./CyberPower%20Grid_tied%20PV%20Inverter%20Modbus%20Protocol%28V0104%29%201.pdf) |
