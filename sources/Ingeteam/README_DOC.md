# Ingeteam — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Ingeteam/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Ingeteam`
- **Sources officielles archivées** : `5` (`5` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600, 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit | 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Ingeteam/README_DOC.md`](../../production/Ingeteam/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ING-008` | [AAA0030IMB02_G.pdf](./AAA0030IMB02_G.pdf) | `primary_spec` | `PDF` | 934.6 KiB | `3766eb2e574e5914...` | [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](../../production/Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) ([`.ini`](../../production/Ingeteam/AAA0030IMB02/WebdynSun/INV_Ingeteam_AAA0030IMB02_Generic.ini)) |
| `SRC-ING-009` | [AAA0030IMB02_O.pdf](./AAA0030IMB02_O.pdf) | `primary_spec` | `PDF` | 771.4 KiB | `59d6e8a9bbfac7c2...` | [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](../../production/Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) ([`.ini`](../../production/Ingeteam/AAA0030IMB02/WebdynSun/INV_Ingeteam_AAA0030IMB02_Generic.ini)) |
| `SRC-ING-010` | [AAS1100IMB08_I_Protocole Modbus.pdf](./AAS1100IMB08_I_Protocole%20Modbus.pdf) | `primary_spec` | `PDF` | 423.2 KiB | `8d4f87e9af7ae884...` | [`OTH_Ingeteam_Modbus_Map_Generic.csv`](../../production/Ingeteam/Modbus_Map/WebdynSunPM/OTH_Ingeteam_Modbus_Map_Generic.csv) ([`.ini`](../../production/Ingeteam/Modbus_Map/WebdynSun/OTH_Ingeteam_Modbus_Map_Generic.ini)) |
| `SRC-ING-011` | [Modbus_Map_Rapid_Fusion_EN.xlsx](./Modbus_Map_Rapid_Fusion_EN.xlsx) | `primary_spec` | `XLSX` | 16.2 KiB | `d13aae6a3efaacd1...` | [`OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv`](../../production/Ingeteam/Rapid_Fusion_EVSE/WebdynSunPM/OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv) ([`.ini`](../../production/Ingeteam/Rapid_Fusion_EVSE/WebdynSun/OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.ini)) |
| `SRC-ING-012` | [Protocole_Entrées monitorées-Ingecon Sun Power Max.pdf](./Protocole_Entr%C3%A9es%20monitor%C3%A9es-Ingecon%20Sun%20Power%20Max.pdf) | `primary_spec` | `PDF` | 329.3 KiB | `73fda92bfa7a693e...` | [`INV_Ingeteam_Modbus_PowerMax_Generic.csv`](../../production/Ingeteam/Modbus_PowerMax/WebdynSunPM/INV_Ingeteam_Modbus_PowerMax_Generic.csv) ([`.ini`](../../production/Ingeteam/Modbus_PowerMax/WebdynSun/INV_Ingeteam_Modbus_PowerMax_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](../../production/Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) | [AAA0030IMB02_G.pdf](./AAA0030IMB02_G.pdf) |
| [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](../../production/Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) | [AAA0030IMB02_O.pdf](./AAA0030IMB02_O.pdf) |
| [`INV_Ingeteam_Modbus_PowerMax_Generic.csv`](../../production/Ingeteam/Modbus_PowerMax/WebdynSunPM/INV_Ingeteam_Modbus_PowerMax_Generic.csv) | [Protocole_Entrées monitorées-Ingecon Sun Power Max.pdf](./Protocole_Entr%C3%A9es%20monitor%C3%A9es-Ingecon%20Sun%20Power%20Max.pdf) |
| [`OTH_Ingeteam_Modbus_Map_Generic.csv`](../../production/Ingeteam/Modbus_Map/WebdynSunPM/OTH_Ingeteam_Modbus_Map_Generic.csv) | [AAS1100IMB08_I_Protocole Modbus.pdf](./AAS1100IMB08_I_Protocole%20Modbus.pdf) |
| [`OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv`](../../production/Ingeteam/Rapid_Fusion_EVSE/WebdynSunPM/OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv) | [Modbus_Map_Rapid_Fusion_EN.xlsx](./Modbus_Map_Rapid_Fusion_EN.xlsx) |
