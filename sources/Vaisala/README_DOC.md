# Vaisala — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Vaisala/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Vaisala`
- **Sources officielles archivées** : `1`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Vaisala/README_DOC.md`](../../production/Vaisala/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-VAI-001` | [Vaisala_WXT530_Modbus_M212248EN.pdf](./Vaisala_WXT530_Modbus_M212248EN.pdf) | `PDF` | 385.5 KiB | `c10108fd51cc9cdf...` | [`SEN_Vaisala_WXT530_Generic.csv`](../../production/Vaisala/WXT530/WebdynSunPM/SEN_Vaisala_WXT530_Generic.csv) ([`.ini`](../../production/Vaisala/WXT530/WebdynSun/SEN_Vaisala_WXT530_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_Vaisala_WXT530_Generic.csv`](../../production/Vaisala/WXT530/WebdynSunPM/SEN_Vaisala_WXT530_Generic.csv) | [Vaisala_WXT530_Modbus_M212248EN.pdf](./Vaisala_WXT530_Modbus_M212248EN.pdf) |
