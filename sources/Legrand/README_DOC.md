# Legrand — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Legrand/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Legrand`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04)
- **Paramètres série / réseau** : 19200 bps | 8 data bits, None/Even parity, 1 stop bit | 0-based (Registers 0x0800..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Legrand/README_DOC.md`](../../production/Legrand/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-LEG-001` | [F02226EN-00(table de registres).pdf](./F02226EN-00%28table%20de%20registres%29.pdf) | `primary_spec` | `PDF` | 2174.7 KiB | `e3c886875323fea0...` | *Référence constructeur* |
| `SRC-LEG-002` | [ModbusTable_EMS_414922-24-25-27_3PN.pdf](./ModbusTable_EMS_414922-24-25-27_3PN.pdf) | `primary_spec` | `PDF` | 287.5 KiB | `dfca7a22cf814876...` | [`MET_Legrand_EMSCX3_Generic.csv`](../../production/Legrand/EMSCX3/WebdynSunPM/MET_Legrand_EMSCX3_Generic.csv) ([`.ini`](../../production/Legrand/EMSCX3/WebdynSun/MET_Legrand_EMSCX3_Generic.ini))<br>[`MET_Legrand_EMS_414922-24-25-27_Generic.csv`](../../production/Legrand/EMS_414922-24-25-27/WebdynSunPM/MET_Legrand_EMS_414922-24-25-27_Generic.csv) ([`.ini`](../../production/Legrand/EMS_414922-24-25-27/WebdynSun/MET_Legrand_EMS_414922-24-25-27_Generic.ini)) |
| `SRC-LEG-003` | [cs141_modbus -UPS LEGRAND-TRIMOD_webdyn.pdf](./cs141_modbus%20-UPS%20LEGRAND-TRIMOD_webdyn.pdf) | `primary_spec` | `PDF` | 441.8 KiB | `45be8954cf91f107...` | [`INV_Legrand_Trimod_Generic.csv`](../../production/Legrand/Trimod/WebdynSunPM/INV_Legrand_Trimod_Generic.csv) ([`.ini`](../../production/Legrand/Trimod/WebdynSun/INV_Legrand_Trimod_Generic.ini)) |
| `SRC-LEG-004` | [modbus412051 LEGRAND EMDX.pdf](./modbus412051%20LEGRAND%20EMDX.pdf) | `primary_spec` | `PDF` | 6215.6 KiB | `3579ecbb8d246de0...` | [`MET_Legrand_EMDX_Generic.csv`](../../production/Legrand/EMDX/WebdynSunPM/MET_Legrand_EMDX_Generic.csv) ([`.ini`](../../production/Legrand/EMDX/WebdynSun/MET_Legrand_EMDX_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Legrand_Trimod_Generic.csv`](../../production/Legrand/Trimod/WebdynSunPM/INV_Legrand_Trimod_Generic.csv) | [cs141_modbus -UPS LEGRAND-TRIMOD_webdyn.pdf](./cs141_modbus%20-UPS%20LEGRAND-TRIMOD_webdyn.pdf) |
| [`MET_Legrand_EMDX_Generic.csv`](../../production/Legrand/EMDX/WebdynSunPM/MET_Legrand_EMDX_Generic.csv) | [modbus412051 LEGRAND EMDX.pdf](./modbus412051%20LEGRAND%20EMDX.pdf) |
| [`MET_Legrand_EMSCX3_Generic.csv`](../../production/Legrand/EMSCX3/WebdynSunPM/MET_Legrand_EMSCX3_Generic.csv) | [ModbusTable_EMS_414922-24-25-27_3PN.pdf](./ModbusTable_EMS_414922-24-25-27_3PN.pdf) |
| [`MET_Legrand_EMS_414922-24-25-27_Generic.csv`](../../production/Legrand/EMS_414922-24-25-27/WebdynSunPM/MET_Legrand_EMS_414922-24-25-27_Generic.csv) | [ModbusTable_EMS_414922-24-25-27_3PN.pdf](./ModbusTable_EMS_414922-24-25-27_3PN.pdf) |
