# Chint — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Chint/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Chint`
- **Sources officielles archivées** : `7` (`6` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit | 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Chint/README_DOC.md`](../../production/Chint/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-CHI-001` | [Chint-100kW125kW_1500V-CPS.pdf](./Chint-100kW125kW_1500V-CPS.pdf) | `primary_spec` | `PDF` | 888.8 KiB | `c4c34cea7404f14f...` | [`INV_Chint_CPS_100_125K_Generic.csv`](../../production/Chint/CPS_100_125K/WebdynSunPM/INV_Chint_CPS_100_125K_Generic.csv) ([`.ini`](../../production/Chint/CPS_100_125K/WebdynSun/INV_Chint_CPS_100_125K_Generic.ini)) |
| `SRC-CHI-002` | [Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf](./Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf) | `primary_spec` | `PDF` | 956.4 KiB | `65a73b62485066cc...` | [`INV_Chint_CPS_275K_12Boost_Generic.csv`](../../production/Chint/CPS_275K_12Boost/WebdynSunPM/INV_Chint_CPS_275K_12Boost_Generic.csv) ([`.ini`](../../production/Chint/CPS_275K_12Boost/WebdynSun/INV_Chint_CPS_275K_12Boost_Generic.ini)) |
| `SRC-CHI-003` | [Chint-50-60kW-Modbus-Map-Spec.pdf](./Chint-50-60kW-Modbus-Map-Spec.pdf) | `primary_spec` | `PDF` | 810.1 KiB | `82330bea650eb1c2...` | [`INV_Chint_CPS_50_60K_Generic.csv`](../../production/Chint/CPS_50_60K/WebdynSunPM/INV_Chint_CPS_50_60K_Generic.csv) ([`.ini`](../../production/Chint/CPS_50_60K/WebdynSun/INV_Chint_CPS_50_60K_Generic.ini)) |
| `SRC-CHI-005` | [DTSU666Manual.pdf](./DTSU666Manual.pdf) | `primary_spec` | `PDF` | 458.5 KiB | `ee99f721c5429e94...` | [`MET_Chint_DTSU666_Generic.csv`](../../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) ([`.ini`](../../production/Chint/DTSU666/WebdynSun/MET_Chint_DTSU666_Generic.ini))<br>[`MET_Chint_DTSU666_H_Generic.csv`](../../production/Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) ([`.ini`](../../production/Chint/DTSU666_H/WebdynSun/MET_Chint_DTSU666_H_Generic.ini)) |
| `SRC-CHI-006` | [Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf](./Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf) | `primary_spec` | `PDF` | 390.5 KiB | `b1149f8557428563...` | [`MET_Chint_DTSU666_Generic.csv`](../../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) ([`.ini`](../../production/Chint/DTSU666/WebdynSun/MET_Chint_DTSU666_Generic.ini))<br>[`MET_Chint_DTSU666_H_Generic.csv`](../../production/Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) ([`.ini`](../../production/Chint/DTSU666_H/WebdynSun/MET_Chint_DTSU666_H_Generic.ini)) |
| `SRC-CHI-007` | [NM8N Electronic type MCCB Communication Protocal-V1.8.pdf](./NM8N%20Electronic%20type%20MCCB%20Communication%20Protocal-V1.8.pdf) | `primary_spec` | `PDF` | 548.1 KiB | `261c80a3a38d2a6c...` | [`OTH_Chint_NM8N_MCCB_Generic.csv`](../../production/Chint/NM8N_MCCB/WebdynSunPM/OTH_Chint_NM8N_MCCB_Generic.csv) ([`.ini`](../../production/Chint/NM8N_MCCB/WebdynSun/OTH_Chint_NM8N_MCCB_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Chint_CPS_100_125K_Generic.csv`](../../production/Chint/CPS_100_125K/WebdynSunPM/INV_Chint_CPS_100_125K_Generic.csv) | [Chint-100kW125kW_1500V-CPS.pdf](./Chint-100kW125kW_1500V-CPS.pdf) |
| [`INV_Chint_CPS_275K_12Boost_Generic.csv`](../../production/Chint/CPS_275K_12Boost/WebdynSunPM/INV_Chint_CPS_275K_12Boost_Generic.csv) | [Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf](./Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf) |
| [`INV_Chint_CPS_50_60K_Generic.csv`](../../production/Chint/CPS_50_60K/WebdynSunPM/INV_Chint_CPS_50_60K_Generic.csv) | [Chint-50-60kW-Modbus-Map-Spec.pdf](./Chint-50-60kW-Modbus-Map-Spec.pdf) |
| [`MET_Chint_DTSU666_Generic.csv`](../../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) | [DTSU666Manual.pdf](./DTSU666Manual.pdf) |
| [`MET_Chint_DTSU666_Generic.csv`](../../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) | [Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf](./Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf) |
| [`MET_Chint_DTSU666_H_Generic.csv`](../../production/Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) | [DTSU666Manual.pdf](./DTSU666Manual.pdf) |
| [`MET_Chint_DTSU666_H_Generic.csv`](../../production/Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) | [Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf](./Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf) |
| [`OTH_Chint_NM8N_MCCB_Generic.csv`](../../production/Chint/NM8N_MCCB/WebdynSunPM/OTH_Chint_NM8N_MCCB_Generic.csv) | [NM8N Electronic type MCCB Communication Protocal-V1.8.pdf](./NM8N%20Electronic%20type%20MCCB%20Communication%20Protocal-V1.8.pdf) |

## 3. Documentation complémentaire, datasheets & télémétrie

| ID Source | Document | Rôle | Format | Taille | SHA-256 |
|---|---|:---:|:---:|---:|:---:|
| `SRC-CHI-004` | [Chint-CPS-Modbus-Comm-User-Manual.pdf](./Chint-CPS-Modbus-Comm-User-Manual.pdf) | `datasheet_reference` | `PDF` | 1286.5 KiB | `2effef605950294a...` |
