# Kstar — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Kstar/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Kstar`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Kstar/README_DOC.md`](../../production/Kstar/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-KST-001` | [3_KSG1－250KInverterModbusCommunicationProtocol3.6.pdf](./3_KSG1%EF%BC%8D250KInverterModbusCommunicationProtocol3.6.pdf) | `primary_spec` | `PDF` | 1287.5 KiB | `e10931717484d843...` | [`INV_Kstar_KIG1-250K_Generic.csv`](../../production/Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv) ([`.ini`](../../production/Kstar/KIG1-250K/WebdynSun/INV_Kstar_KIG1-250K_Generic.ini))<br>[`INV_Kstar_KSG1-250K_Generic.csv`](../../production/Kstar/KSG1-250K/WebdynSunPM/INV_Kstar_KSG1-250K_Generic.csv) ([`.ini`](../../production/Kstar/KSG1-250K/WebdynSun/INV_Kstar_KSG1-250K_Generic.ini)) |
| `SRC-KST-002` | [KSG1_250K inverter MODBUS communication protocol V3.7 standard 20240614 (English).pdf](./KSG1_250K%20inverter%20MODBUS%20communication%20protocol%20V3.7%20standard%2020240614%20%28English%29.pdf) | `primary_spec` | `PDF` | 698.3 KiB | `546181135533b0d2...` | [`INV_Kstar_KIG1-250K_Generic.csv`](../../production/Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv) ([`.ini`](../../production/Kstar/KIG1-250K/WebdynSun/INV_Kstar_KIG1-250K_Generic.ini)) |
| `SRC-KST-003` | [KSTAR_KSG1－60K Inverter Modbus Communication Protocol.pdf](./KSTAR_KSG1%EF%BC%8D60K%20Inverter%20Modbus%20Communication%20Protocol.pdf) | `primary_spec` | `PDF` | 189.1 KiB | `96dd4162f60f15bd...` | [`INV_Kstar_KSG_1_60K_Generic.csv`](../../production/Kstar/KSG_1_60K/WebdynSunPM/INV_Kstar_KSG_1_60K_Generic.csv) ([`.ini`](../../production/Kstar/KSG_1_60K/WebdynSun/INV_Kstar_KSG_1_60K_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Kstar_KIG1-250K_Generic.csv`](../../production/Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv) | [3_KSG1－250KInverterModbusCommunicationProtocol3.6.pdf](./3_KSG1%EF%BC%8D250KInverterModbusCommunicationProtocol3.6.pdf) |
| [`INV_Kstar_KIG1-250K_Generic.csv`](../../production/Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv) | [KSG1_250K inverter MODBUS communication protocol V3.7 standard 20240614 (English).pdf](./KSG1_250K%20inverter%20MODBUS%20communication%20protocol%20V3.7%20standard%2020240614%20%28English%29.pdf) |
| [`INV_Kstar_KSG1-250K_Generic.csv`](../../production/Kstar/KSG1-250K/WebdynSunPM/INV_Kstar_KSG1-250K_Generic.csv) | [3_KSG1－250KInverterModbusCommunicationProtocol3.6.pdf](./3_KSG1%EF%BC%8D250KInverterModbusCommunicationProtocol3.6.pdf) |
| [`INV_Kstar_KSG_1_60K_Generic.csv`](../../production/Kstar/KSG_1_60K/WebdynSunPM/INV_Kstar_KSG_1_60K_Generic.csv) | [KSTAR_KSG1－60K Inverter Modbus Communication Protocol.pdf](./KSTAR_KSG1%EF%BC%8D60K%20Inverter%20Modbus%20Communication%20Protocol.pdf) |
