# Comet — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Comet/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Comet`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Comet/README_DOC.md`](../../production/Comet/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-COM-001` | [ie-snc-t03_4_10-t5410-07.pdf](./ie-snc-t03_4_10-t5410-07.pdf) | `primary_spec` | `PDF` | 683.9 KiB | `567e49f27ff86fac...` | [`SEN_Comet_T0310_T0410_Generic.csv`](../../production/Comet/T0310_T0410/WebdynSunPM/SEN_Comet_T0310_T0410_Generic.csv) ([`.ini`](../../production/Comet/T0310_T0410/WebdynSun/SEN_Comet_T0310_T0410_Generic.ini)) |
| `SRC-COM-002` | [ie-snc-t33_4_11-t73_4_10-09.pdf](./ie-snc-t33_4_11-t73_4_10-09.pdf) | `primary_spec` | `PDF` | 1055.4 KiB | `5924f9c23bc0e1c2...` | [`SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv`](../../production/Comet/T3311_T3411_T7310_T7410/WebdynSunPM/SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv) ([`.ini`](../../production/Comet/T3311_T3411_T7310_T7410/WebdynSun/SEN_Comet_T3311_T3411_T7310_T7410_Generic.ini)) |
| `SRC-COM-003` | [ie-snc-t3419-t73_4_11-11.pdf](./ie-snc-t3419-t73_4_11-11.pdf) | `primary_spec` | `PDF` | 1292.1 KiB | `910271795a87996b...` | [`SEN_Comet_T3419_T7311_T7411_Generic.csv`](../../production/Comet/T3419_T7311_T7411/WebdynSunPM/SEN_Comet_T3419_T7311_T7411_Generic.csv) ([`.ini`](../../production/Comet/T3419_T7311_T7411/WebdynSun/SEN_Comet_T3419_T7311_T7411_Generic.ini)) |
| `SRC-COM-004` | [ie-snc-tx5xx.pdf](./ie-snc-tx5xx.pdf) | `primary_spec` | `PDF` | 2191.3 KiB | `f4785e10d22af9ed...` | [`SEN_Comet_Tx5xx_Generic.csv`](../../production/Comet/Tx5xx/WebdynSunPM/SEN_Comet_Tx5xx_Generic.csv) ([`.ini`](../../production/Comet/Tx5xx/WebdynSun/SEN_Comet_Tx5xx_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_Comet_T0310_T0410_Generic.csv`](../../production/Comet/T0310_T0410/WebdynSunPM/SEN_Comet_T0310_T0410_Generic.csv) | [ie-snc-t03_4_10-t5410-07.pdf](./ie-snc-t03_4_10-t5410-07.pdf) |
| [`SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv`](../../production/Comet/T3311_T3411_T7310_T7410/WebdynSunPM/SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv) | [ie-snc-t33_4_11-t73_4_10-09.pdf](./ie-snc-t33_4_11-t73_4_10-09.pdf) |
| [`SEN_Comet_T3419_T7311_T7411_Generic.csv`](../../production/Comet/T3419_T7311_T7411/WebdynSunPM/SEN_Comet_T3419_T7311_T7411_Generic.csv) | [ie-snc-t3419-t73_4_11-11.pdf](./ie-snc-t3419-t73_4_11-11.pdf) |
| [`SEN_Comet_Tx5xx_Generic.csv`](../../production/Comet/Tx5xx/WebdynSunPM/SEN_Comet_Tx5xx_Generic.csv) | [ie-snc-tx5xx.pdf](./ie-snc-tx5xx.pdf) |
