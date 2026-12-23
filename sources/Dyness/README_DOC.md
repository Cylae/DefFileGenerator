# Dyness — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Dyness/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Dyness`
- **Sources officielles archivées** : `2`
- **Protocole standard** : Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600, 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit | 0-based (Registers 0x1000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Dyness/README_DOC.md`](../../production/Dyness/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-DYN-PROTOCOL-CSV` | [Dyness_DH_Series_Modbus_Protocol_V2.2.csv](./Dyness_DH_Series_Modbus_Protocol_V2.2.csv) | `CSV` | 141.0 KiB | `5c477cfbe800333c...` | [`BAT_Dyness_DH_Series_Generic.csv`](../../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) ([`.ini`](../../production/Dyness/DH_Series/WebdynSun/BAT_Dyness_DH_Series_Generic.ini)) |
| `SRC-DYN-001` | [Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx](./Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx) | `XLSX` | 157.4 KiB | `9055623d77daec8d...` | [`BAT_Dyness_DH_Series_Generic.csv`](../../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) ([`.ini`](../../production/Dyness/DH_Series/WebdynSun/BAT_Dyness_DH_Series_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`BAT_Dyness_DH_Series_Generic.csv`](../../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) | [Dyness_DH_Series_Modbus_Protocol_V2.2.csv](./Dyness_DH_Series_Modbus_Protocol_V2.2.csv) |
| [`BAT_Dyness_DH_Series_Generic.csv`](../../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) | [Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx](./Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx) |
