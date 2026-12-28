# Zigor — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Zigor/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Zigor`
- **Sources officielles archivées** : `3` (`3` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Zigor/README_DOC.md`](../../production/Zigor/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ZIG-001` | [WPM_Inverter_ZIGOR_STR120-250.csv](./WPM_Inverter_ZIGOR_STR120-250.csv) | `primary_spec` | `CSV` | 127.9 KiB | `440450d08b589c3a...` | [`INV_Zigor_STR120_250_Generic.csv`](../../production/Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv) ([`.ini`](../../production/Zigor/STR120_250/WebdynSun/INV_Zigor_STR120_250_Generic.ini)) |
| `SRC-ZIG-002` | [WPM_Inverter_ZIGOR_STR20-50.csv](./WPM_Inverter_ZIGOR_STR20-50.csv) | `primary_spec` | `CSV` | 6.9 KiB | `5b33edb0aea593ab...` | [`INV_Zigor_STR20_50_Generic.csv`](../../production/Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) ([`.ini`](../../production/Zigor/STR20_50/WebdynSun/INV_Zigor_STR20_50_Generic.ini)) |
| `SRC-ZIG-003` | [ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf](./ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf) | `primary_spec` | `PDF` | 562.8 KiB | `cdf06659a22572e9...` | [`INV_Zigor_STR120_250_Generic.csv`](../../production/Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv) ([`.ini`](../../production/Zigor/STR120_250/WebdynSun/INV_Zigor_STR120_250_Generic.ini))<br>[`INV_Zigor_STR20_50_Generic.csv`](../../production/Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) ([`.ini`](../../production/Zigor/STR20_50/WebdynSun/INV_Zigor_STR20_50_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Zigor_STR120_250_Generic.csv`](../../production/Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv) | [WPM_Inverter_ZIGOR_STR120-250.csv](./WPM_Inverter_ZIGOR_STR120-250.csv) |
| [`INV_Zigor_STR120_250_Generic.csv`](../../production/Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv) | [ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf](./ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf) |
| [`INV_Zigor_STR20_50_Generic.csv`](../../production/Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) | [WPM_Inverter_ZIGOR_STR20-50.csv](./WPM_Inverter_ZIGOR_STR20-50.csv) |
| [`INV_Zigor_STR20_50_Generic.csv`](../../production/Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) | [ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf](./ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf) |
