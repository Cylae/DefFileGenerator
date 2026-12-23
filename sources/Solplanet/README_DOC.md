# Solplanet — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Solplanet/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Solplanet`
- **Sources officielles archivées** : `11`
- **Protocole standard** : Modbus TCP / RTU (FC 03, 04)
- **Paramètres série / réseau** : TCP Port 502 / RS485 9600 | 8 data bits, None parity, 1 stop bit | 0-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Solplanet/README_DOC.md`](../../production/Solplanet/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-SOL-012` | [AISWEIModbusProtocol - V2.1.11(external)(1).xlsx](./AISWEIModbusProtocol%20-%20V2.1.11%28external%29%281%29.xlsx) | `XLSX` | 209.6 KiB | `da71d6332fdddf8f...` | [`OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv`](../../production/Solplanet/AISWEIModbusProtocol_-/WebdynSunPM/OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv) ([`.ini`](../../production/Solplanet/AISWEIModbusProtocol_-/WebdynSun/OTH_Solplanet_AISWEIModbusProtocol_-_Generic.ini)) |
| `SRC-SOL-013` | [Ailogger modbus TCP user manual V1.2 202404.pdf](./Ailogger%20modbus%20TCP%20user%20manual%20V1.2%20202404.pdf) | `PDF` | 5823.5 KiB | `40a9ba06b5198685...` | *Référence constructeur* |
| `SRC-SOL-014` | [MB001_ASW GEN-Modbus-en_V2.1.12.pdf](./MB001_ASW%20GEN-Modbus-en_V2.1.12.pdf) | `PDF` | 1520.5 KiB | `02e779073a950837...` | [`INV_Solplanet_ASW_Series_Generic.csv`](../../production/Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) ([`.ini`](../../production/Solplanet/ASW_Series/WebdynSun/INV_Solplanet_ASW_Series_Generic.ini)) |
| `SRC-SOL-015` | [MB001_ASW GEN-Modbus-en_V2.1.3.pdf](./MB001_ASW%20GEN-Modbus-en_V2.1.3.pdf) | `PDF` | 526.7 KiB | `8fdda8d34098f248...` | [`INV_Solplanet_ASW_Series_Generic.csv`](../../production/Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) ([`.ini`](../../production/Solplanet/ASW_Series/WebdynSun/INV_Solplanet_ASW_Series_Generic.ini)) |
| `SRC-SOL-016` | [solplanet_V1_Addr3_PM.csv](./telemetry/solplanet_V1_Addr3_PM.csv) | `CSV` | 0.1 KiB | `d9fa6d14d9a71a71...` | *Référence constructeur* |
| `SRC-SOL-017` | [solplanet_V1_Addr4_PM.csv](./telemetry/solplanet_V1_Addr4_PM.csv) | `CSV` | 0.1 KiB | `d5c445eba5f864ca...` | *Référence constructeur* |
| `SRC-SOL-018` | [solplanet_V1_Addr5_PM.csv](./telemetry/solplanet_V1_Addr5_PM.csv) | `CSV` | 0.1 KiB | `fdc5159a3b611dd8...` | *Référence constructeur* |
| `SRC-SOL-019` | [solplanet_V1_Addr6_PM.csv](./telemetry/solplanet_V1_Addr6_PM.csv) | `CSV` | 0.1 KiB | `e6503c4ecc4ee85f...` | *Référence constructeur* |
| `SRC-SOL-020` | [solplanet_V1_Addr7_PM.csv](./telemetry/solplanet_V1_Addr7_PM.csv) | `CSV` | 0.1 KiB | `e50404cca28850ac...` | *Référence constructeur* |
| `SRC-SOL-021` | [solplanet_V1_Addr8_PM.csv](./telemetry/solplanet_V1_Addr8_PM.csv) | `CSV` | 0.1 KiB | `447690bd7e6b699e...` | *Référence constructeur* |
| `SRC-SOL-022` | [solplanet_V1_Addr9_PM.csv](./telemetry/solplanet_V1_Addr9_PM.csv) | `CSV` | 0.1 KiB | `59476eca753a49f0...` | *Référence constructeur* |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Solplanet_ASW_Series_Generic.csv`](../../production/Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) | [MB001_ASW GEN-Modbus-en_V2.1.12.pdf](./MB001_ASW%20GEN-Modbus-en_V2.1.12.pdf) |
| [`INV_Solplanet_ASW_Series_Generic.csv`](../../production/Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) | [MB001_ASW GEN-Modbus-en_V2.1.3.pdf](./MB001_ASW%20GEN-Modbus-en_V2.1.3.pdf) |
| [`OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv`](../../production/Solplanet/AISWEIModbusProtocol_-/WebdynSunPM/OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv) | [AISWEIModbusProtocol - V2.1.11(external)(1).xlsx](./AISWEIModbusProtocol%20-%20V2.1.11%28external%29%281%29.xlsx) |
