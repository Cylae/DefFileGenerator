# Growatt — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Growatt/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Growatt`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06)
- **Paramètres série / réseau** : 9600, 115200 bps | 8 data bits, None parity, 1 stop bit | 0-based (Holding Registers 0.. / Input Registers 0..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Growatt/README_DOC.md`](../../production/Growatt/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-GRO-001` | [Growatt PV Inverter Modbus RS485 RTU Protocol V3 14.pdf](./Growatt%20PV%20Inverter%20Modbus%20RS485%20RTU%20Protocol%20V3%2014.pdf) | `primary_spec` | `PDF` | 882.1 KiB | `599cb825d3e8f83f...` | [`INV_Growatt_PV_Inverter_Generic.csv`](../../production/Growatt/PV_Inverter/WebdynSunPM/INV_Growatt_PV_Inverter_Generic.csv) ([`.ini`](../../production/Growatt/PV_Inverter/WebdynSun/INV_Growatt_PV_Inverter_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Growatt_PV_Inverter_Generic.csv`](../../production/Growatt/PV_Inverter/WebdynSunPM/INV_Growatt_PV_Inverter_Generic.csv) | [Growatt PV Inverter Modbus RS485 RTU Protocol V3 14.pdf](./Growatt%20PV%20Inverter%20Modbus%20RS485%20RTU%20Protocol%20V3%2014.pdf) |
